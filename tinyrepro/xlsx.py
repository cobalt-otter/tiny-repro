"""Read and rewrite the supported single-sheet subset of OOXML."""

import io
import math
import re
import struct
import zipfile
import zlib
from dataclasses import dataclass
from datetime import date, time
from typing import NamedTuple, Optional, Sequence
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, quoteattr

from .formats import MAX_COLUMNS, MAX_INPUT_BYTES, MAX_ROWS, check_dimensions, check_headers, check_indices


MAX_XML_BYTES = 16 * 1024 * 1024
MAX_XML_NODES = 800_000
MAX_XML_DEPTH = 32
MAX_SHARED_STRINGS = 250_256

SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT = "http://schemas.openxmlformats.org/package/2006/content-types"
CORE = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
EXTENDED = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_IGNORABLE = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable"
XR_UID = "{http://schemas.microsoft.com/office/spreadsheetml/2014/revision}uid"
DESCENT = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac}dyDescent"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REL_ID = f"{{{OFFICE}}}id"
REL_CONTENT = "application/vnd.openxmlformats-package.relationships+xml"
PREFIX = "application/vnd.openxmlformats-officedocument."
SHEET_PATH = r"xl/worksheets/sheet(?:[1-9][0-9]{0,8})?\.xml"
ADMIN = frozenset(("[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels"))
ROOT_PARTS = {
    f"{OFFICE}/officeDocument": (r"xl/workbook\.xml", PREFIX + "spreadsheetml.sheet.main+xml"),
    CORE: (r"docProps/core\.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
    f"{OFFICE}/extended-properties": (r"docProps/app\.xml", PREFIX + "extended-properties+xml"),
}
WORKBOOK_PARTS = {
    f"{OFFICE}/worksheet": (SHEET_PATH, PREFIX + "spreadsheetml.worksheet+xml"),
    f"{OFFICE}/sharedStrings": (r"xl/sharedStrings\.xml", PREFIX + "spreadsheetml.sharedStrings+xml"),
    f"{OFFICE}/styles": (r"xl/styles\.xml", PREFIX + "spreadsheetml.styles+xml"),
    f"{OFFICE}/theme": (r"xl/theme/theme1\.xml", PREFIX + "theme+xml"),
}
PART_NAMES = tuple(part[0] for part in (*ROOT_PARTS.values(), *WORKBOOK_PARTS.values()))
NUMBER = re.compile(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?")
COORDINATE = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,4})")
XSTRING_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")
ISO_DATE = re.compile(r"([0-9]{4}-[0-9]{2}-[0-9]{2})(?:T(.+))?")
ISO_TIME = re.compile(r"([0-9]{2}):([0-9]{2}):([0-9]{2})(?:\.[0-9]{1,9})?(?:Z|([+-])([0-9]{2}):([0-9]{2}))?")
ERRORS = frozenset(("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"))


class Cell(NamedTuple):
    kind: str
    value: Optional[str]
    shared: bool = False


MISSING = Cell("blank", None)
EMPTY = Cell("blank", "")


def _tag(name: str, namespace: str = SS) -> str:
    return f"{{{namespace}}}{name}"


def _label(node: ET.Element) -> str:
    return node.tag.rsplit("}", 1)[-1][:70]


def _attrs(node: ET.Element, allowed: Sequence[str] = ()) -> None:
    if any(name not in allowed for name in node.attrib):
        raise ValueError(f"unsupported XLSX attributes on {_label(node)}")


def _children(node: ET.Element) -> list[ET.Element]:
    if (node.text or "").strip() or any((child.tail or "").strip() for child in node):
        raise ValueError(f"unexpected text in XLSX {_label(node)}")
    return list(node)


def _unique(node: ET.Element, allowed: Sequence[str]) -> dict[str, ET.Element]:
    found = {}
    for child in _children(node):
        name = _label(child)
        if name not in allowed or child.tag != _tag(name) or name in found:
            raise ValueError(f"unsupported or duplicate XLSX {name}")
        found[name] = child
    return found


def _empty(node: ET.Element, allowed: Sequence[str] = ()) -> None:
    _attrs(node, allowed)
    if _children(node):
        raise ValueError(f"unsupported XLSX {_label(node)} contents")


def _root(node: ET.Element, name: str, namespace: str = SS) -> None:
    if node.tag != _tag(name, namespace):
        raise ValueError(f"invalid XLSX XML root, expected {name}")


class _BoundedTree(ET.TreeBuilder):
    def __init__(self):
        super().__init__()
        self.depth = 0
        self.nodes = 0

    def start(self, tag, attrs):
        self.depth += 1
        self.nodes += 1
        if self.depth > MAX_XML_DEPTH or self.nodes > MAX_XML_NODES:
            raise ValueError("XLSX XML exceeds the element count or nesting limit")
        return super().start(tag, attrs)

    def end(self, tag):
        self.depth -= 1
        return super().end(tag)

    def doctype(self, name, public_id, system_id):
        raise ValueError("XLSX XML DOCTYPE and entities are unsupported")

    def pi(self, target, text):
        raise ValueError("XLSX XML processing instructions are unsupported")


def _read_part(archive: zipfile.ZipFile, path: str) -> ET.Element:
    with archive.open(path) as stream:
        raw = stream.read(MAX_XML_BYTES + 1)
    if len(raw) > MAX_XML_BYTES:
        raise ValueError("XLSX expanded XML exceeds the size limit")
    try:
        # Decode first so UTF-16 and other encodings cannot bypass XML validation.
        text = raw.decode("utf-8-sig")
        return ET.fromstring(text, parser=ET.XMLParser(encoding="UTF-8", target=_BoundedTree()))
    except (ET.ParseError, UnicodeDecodeError) as exc:
        raise ValueError(f"malformed UTF-8 XLSX XML in {path}") from exc


def _check_members(archive: zipfile.ZipFile) -> set[str]:
    entries = archive.infolist()
    names = {entry.filename for entry in entries}
    if len(entries) != len(names):
        raise ValueError("XLSX archive contains duplicate part names")
    if not ADMIN.issubset(names):
        raise ValueError("XLSX archive is missing required package parts")
    if len(names) > len(ADMIN) + len(PART_NAMES):
        raise ValueError("XLSX archive contains unsupported parts")
    for entry in entries:
        if entry.orig_filename != entry.filename:
            raise ValueError("XLSX archive contains a noncanonical part name")
        if (entry.filename not in ADMIN
                and not any(re.fullmatch(pattern, entry.filename) for pattern in PART_NAMES)):
            raise ValueError("XLSX archive contains unsupported parts")
        if entry.flag_bits & 1 or entry.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise ValueError("XLSX archive uses encryption or unsupported compression")
    if sum(entry.file_size for entry in entries) > MAX_XML_BYTES:
        raise ValueError(f"XLSX expanded XML exceeds the {MAX_XML_BYTES:,}-byte size limit")
    return names


def _relationships(node: ET.Element, parts: dict, prefix: str) -> dict[str, tuple[str, str]]:
    _root(node, "Relationships", PACKAGE)
    _attrs(node)
    result = {}
    seen_ids = set()
    for child in _children(node):
        _root(child, "Relationship", PACKAGE)
        _empty(child, ("Id", "Target", "TargetMode", "Type"))
        if child.get("TargetMode", "Internal") != "Internal":
            raise ValueError("XLSX external relationships are unsupported")
        kind = child.get("Type")
        relationship = child.get("Id", "")
        if kind not in parts or kind in result or not relationship or relationship in seen_ids:
            raise ValueError("XLSX contains an unsupported or duplicate relationship")
        target = child.get("Target", "")
        path = target[1:] if target.startswith("/") else prefix + target
        if not re.fullmatch(parts[kind][0], path):
            raise ValueError("XLSX relationship has an unsupported target")
        result[kind] = (relationship, path)
        seen_ids.add(relationship)
    return result


def _content_types(node: ET.Element, expected: dict[str, str]) -> None:
    _root(node, "Types", CONTENT)
    _attrs(node)
    defaults = {}
    overrides = {}
    for child in _children(node):
        if child.tag == _tag("Default", CONTENT):
            _empty(child, ("Extension", "ContentType"))
            ext = child.get("Extension")
            kind = child.get("ContentType")
            if ext in defaults or (ext, kind) not in (("xml", "application/xml"), ("rels", REL_CONTENT)):
                raise ValueError("XLSX contains an unsupported default content type")
            defaults[ext] = kind
        elif child.tag == _tag("Override", CONTENT):
            _empty(child, ("PartName", "ContentType"))
            path = child.get("PartName", "")
            kind = child.get("ContentType")
            if not path.startswith("/") or path[1:] not in expected or path[1:] in overrides or kind != expected[path[1:]]:
                raise ValueError("XLSX contains an unsupported or duplicate content type")
            overrides[path[1:]] = kind
        else:
            raise ValueError("XLSX contains an unsupported content type declaration")
    if defaults.get("rels") != REL_CONTENT or overrides != expected:
        raise ValueError("XLSX is missing required content type declarations")


def _sheet_name(workbook: ET.Element, sheet_id: str) -> str:
    _root(workbook, "workbook")
    _attrs(workbook, (MC_IGNORABLE,))
    parts = _unique(workbook, ("fileVersion", "workbookPr", "workbookProtection", "bookViews", "sheets", "definedNames", "calcPr"))
    for key, attrs in {
        "fileVersion": ("appName", "lastEdited", "lowestEdited", "rupBuild"),
        "workbookProtection": (),
        "definedNames": (),
        "calcPr": ("calcId", "fullCalcOnLoad", "calcMode", "calcCompleted"),
    }.items():
        if key in parts:
            _empty(parts[key], attrs)
    if "workbookPr" in parts:
        properties = parts["workbookPr"]
        _empty(properties, ("date1904", "defaultThemeVersion", "filterPrivacy"))
        if properties.get("date1904", "0") not in ("0", "false"):
            raise ValueError("XLSX 1904 date-system workbooks are unsupported")
    if "bookViews" in parts:
        views = parts["bookViews"]
        _attrs(views)
        view = _unique(views, ("workbookView",)).get("workbookView")
        if view is not None:
            _empty(view, (
                "activeTab", "autoFilterDateGrouping", "firstSheet", "minimized", "showHorizontalScroll",
                "showSheetTabs", "showVerticalScroll", "tabRatio", "visibility", "windowHeight",
                "windowWidth", "xWindow", "yWindow",
            ))
            if (view.get("firstSheet", "0") != "0" or view.get("activeTab", "0") != "0"
                    or view.get("visibility", "visible") != "visible"):
                raise ValueError("XLSX workbook contains an unsupported sheet view")
    sheets = parts.get("sheets")
    if sheets is None:
        raise ValueError("XLSX workbook must have one visible sheet")
    _attrs(sheets)
    entries = _children(sheets)
    if len(entries) != 1:
        raise ValueError("XLSX workbook must have one visible sheet")
    sheet = entries[0]
    _root(sheet, "sheet")
    _empty(sheet, ("name", "sheetId", "state", REL_ID, XR_UID))
    name = sheet.get("name", "")
    if (sheet.get("state", "visible") != "visible" or sheet.get(REL_ID) != sheet_id
            or not re.fullmatch(r"[1-9][0-9]{0,9}", sheet.get("sheetId", ""))
            or not name or len(name.encode("utf-16-le")) > 62
            or any(char in name for char in "[]:*?/\\\r\n\t") or name.startswith("'") or name.endswith("'")):
        raise ValueError("XLSX workbook must have one valid visible sheet")
    return name


def _default_styles(root: ET.Element) -> None:
    _root(root, "styleSheet")
    _attrs(root, (MC_IGNORABLE,))
    groups = _unique(root, (
        "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs",
        "tableStyles", "colors",
    ))
    for key, group in groups.items():
        if key == "colors":
            _attrs(group)
            indexed = _unique(group, ("indexedColors",)).get("indexedColors")
            if indexed is not None:
                _attrs(indexed)
                for color in _children(indexed):
                    _root(color, "rgbColor")
                    _empty(color, ("rgb",))
                    if not re.fullmatch(r"[a-fA-F0-9]{8}", color.get("rgb", "")):
                        raise ValueError("unsupported XLSX style color")
            continue
        if key == "tableStyles":
            _empty(group, ("count", "defaultTableStyle", "defaultPivotStyle"))
            if group.get("count", "0") != "0":
                raise ValueError("XLSX table styles are unsupported")
            continue
        _attrs(group, ("count",))
        children = _children(group)
        limit = 2 if key == "fills" else 1
        if ((key in ("numFmts", "dxfs") and children) or len(children) > limit
                or group.get("count", str(len(children))) != str(len(children))):
            raise ValueError("XLSX custom cell styles are unsupported")
        for index, child in enumerate(children):
            _default_style_item(key, index, child)


def _default_style_item(group: str, index: int, node: ET.Element) -> None:
    if group == "fonts":
        _root(node, "font")
        _attrs(node)
        defaults = {
            "name": ("Calibri", "Aptos", "Aptos Narrow"), "family": ("2",),
            "sz": ("11", "12"), "scheme": ("minor",),
        }
        for key, child in _unique(node, (*defaults, "color")).items():
            if key == "color":
                _empty(child, ("theme", "rgb", "indexed", "auto"))
                if child.attrib not in ({"theme": "1"}, {"rgb": "FF000000"}, {"indexed": "64"}, {"auto": "1"}):
                    raise ValueError("XLSX custom cell style font color is unsupported")
            else:
                _empty(child, ("val",))
                if child.get("val") not in defaults[key]:
                    raise ValueError("XLSX custom cell style font is unsupported")
    elif group == "fills":
        _root(node, "fill")
        _attrs(node)
        pattern = _unique(node, ("patternFill",)).get("patternFill")
        if pattern is not None:
            _empty(pattern, ("patternType",))
            default = "none" if index == 0 else "gray125"
            if pattern.get("patternType", default) != default:
                raise ValueError("XLSX custom cell style fills are unsupported")
    elif group == "borders":
        _root(node, "border")
        _attrs(node)
        for border in _unique(node, ("left", "right", "top", "bottom", "diagonal", "vertical", "horizontal")).values():
            _empty(border)
    elif group in ("cellStyleXfs", "cellXfs"):
        _root(node, "xf")
        indexes = ("numFmtId", "fontId", "fillId", "borderId", "xfId", "pivotButton", "quotePrefix")
        flags = ("applyNumberFormat", "applyFont", "applyFill", "applyBorder", "applyAlignment", "applyProtection")
        _empty(node, (*indexes, *flags))
        if any(node.get(name, "0") not in ("0", "false") for name in indexes + flags):
            raise ValueError("XLSX custom cell styles or number formats are unsupported")
    else:
        _root(node, "cellStyle")
        _empty(node, ("name", "xfId", "builtinId", "hidden"))
        if (node.get("name") != "Normal" or node.get("xfId", "0") != "0"
                or node.get("builtinId", "0") != "0" or node.get("hidden", "0") not in ("0", "false")):
            raise ValueError("XLSX custom named cell styles are unsupported")


def _discard_metadata(archive: zipfile.ZipFile, names: set[str]) -> None:
    for path, name, namespace in (
        ("docProps/app.xml", "Properties", EXTENDED), ("docProps/core.xml", "coreProperties", CORE),
        ("xl/theme/theme1.xml", "theme", DRAWING),
    ):
        if path not in names:
            continue
        root = _read_part(archive, path)
        _root(root, name, namespace)
        if path == "xl/theme/theme1.xml" and root.get("name") not in ("Office Theme", "Office"):
            raise ValueError("XLSX custom themes and styles are unsupported")
        if any(attr.startswith(f"{{{OFFICE}}}") for node in root.iter() for attr in node.attrib):
            raise ValueError("XLSX metadata relationships are unsupported")


def _decode_xstring(value: str) -> str:
    # Decoding once makes _x005F_x0041_ a literal _x0041_, as specified by OOXML.
    decoded = XSTRING_ESCAPE.sub(lambda match: chr(int(match[1], 16)), value)
    try:
        encoded = decoded.encode("utf-16-le", "surrogatepass")
        if len(encoded) > 65_534:
            raise ValueError("XLSX text exceeds the 32,767-character cell limit")
        return encoded.decode("utf-16-le")
    except UnicodeError as exc:
        raise ValueError("XLSX text contains an invalid escaped Unicode character") from exc


def _text(node: ET.Element, space: bool = False) -> str:
    _attrs(node, (SPACE,) if space else ())
    if len(node) or node.get(SPACE, "default") not in ("preserve", "default"):
        raise ValueError(f"invalid plain XLSX {_label(node)} value")
    return node.text or ""


def _plain_string(node: ET.Element) -> str:
    _attrs(node)
    items = _children(node)
    if len(items) != 1 or items[0].tag != _tag("t"):
        raise ValueError("XLSX rich or non-plain strings are unsupported")
    value = _text(items[0], space=True)
    _decode_xstring(value)
    return value


def _shared_strings(root: ET.Element) -> tuple[str, ...]:
    _root(root, "sst")
    _attrs(root, ("count", "uniqueCount"))
    entries = _children(root)
    if len(entries) > MAX_SHARED_STRINGS:
        raise ValueError("XLSX exceeds the shared string limit")
    count = root.get("count", "0")
    unique = root.get("uniqueCount", str(len(entries)))
    if not re.fullmatch(r"[0-9]{1,10}", count) or not re.fullmatch(r"[0-9]{1,10}", unique) or int(unique) != len(entries):
        raise ValueError("invalid XLSX shared string table count")
    for item in entries:
        _root(item, "si")
    return tuple(_plain_string(item) for item in entries)


def _coordinate(value: str) -> tuple[int, int]:
    match = COORDINATE.fullmatch(value)
    if match is None:
        raise ValueError("invalid XLSX cell coordinate")
    column = 0
    for letter in match[1]:
        column = column * 26 + ord(letter) - ord("A") + 1
    row = int(match[2])
    if column > MAX_COLUMNS:
        raise ValueError("XLSX cell coordinate exceeds the column limit")
    if row > MAX_ROWS + 1:
        raise ValueError("XLSX cell coordinate exceeds the row limit")
    return column, row


def _check_date(value: str) -> None:
    try:
        match = ISO_DATE.fullmatch(value)
        if match:
            date.fromisoformat(match[1])
            if match[2] is None:
                return
            value = match[2]
        match = ISO_TIME.fullmatch(value)
        if not match:
            raise ValueError
        time(int(match[1]), int(match[2]), int(match[3]))
        if match[4] and (int(match[5]) > 23 or int(match[6]) > 59):
            raise ValueError
    except ValueError as exc:
        raise ValueError("invalid XLSX ISO date or time cell") from exc


def _cell(node: ET.Element, shared: tuple[str, ...]) -> Cell:
    if any(child.tag == _tag("f") for child in node):
        raise ValueError("XLSX formulas are unsupported")
    _attrs(node, ("r", "s", "t"))
    if node.get("s", "0") != "0":
        raise ValueError("XLSX non-default cell styles are unsupported")
    kind = node.get("t", "n")
    fields = _unique(node, ("v", "is"))
    if kind == "inlineStr":
        if not fields:
            return EMPTY
        if len(fields) == 1 and "is" in fields:
            return Cell("text", _plain_string(fields["is"]))
        raise ValueError("invalid XLSX inline text cell")
    if kind == "n" and not fields:
        return EMPTY
    if len(fields) != 1 or "v" not in fields:
        raise ValueError("invalid XLSX scalar cell")
    value = _text(fields["v"])
    if kind == "s":
        if not re.fullmatch(r"[0-9]{1,6}", value) or int(value) >= len(shared):
            raise ValueError("invalid XLSX shared string index")
        return Cell("text", shared[int(value)], shared=True)
    if kind == "n":
        if not value:
            return EMPTY
        if len(value) > 128 or not NUMBER.fullmatch(value) or not math.isfinite(float(value)):
            raise ValueError("invalid XLSX number cell")
        return Cell("number", value)
    if kind == "b":
        if value not in ("0", "1"):
            raise ValueError("invalid XLSX boolean cell")
        return Cell("boolean", value)
    if kind == "d":
        _check_date(value)
        return Cell("date", value)
    if kind == "e":
        if value not in ERRORS:
            raise ValueError("unsupported XLSX error cell value")
        return Cell("error", value)
    raise ValueError("unsupported XLSX cell type; cached formula values are unsupported")


def _worksheet_metadata(parts: dict[str, ET.Element]) -> None:
    if "sheetPr" in parts:
        properties = parts["sheetPr"]
        _attrs(properties)
        defaults = _unique(properties, ("outlinePr", "pageSetUpPr"))
        if "outlinePr" in defaults:
            _empty(defaults["outlinePr"], ("summaryBelow", "summaryRight", "showOutlineSymbols", "applyStyles"))
            if defaults["outlinePr"].get("applyStyles", "0") not in ("0", "false"):
                raise ValueError("XLSX outline styles are unsupported")
        if "pageSetUpPr" in defaults:
            _empty(defaults["pageSetUpPr"])
    if "dimension" in parts:
        node = parts["dimension"]
        _empty(node, ("ref",))
        coordinates = node.get("ref", "").split(":")
        if len(coordinates) not in (1, 2):
            raise ValueError("invalid XLSX dimension")
        for coordinate in coordinates:
            _coordinate(coordinate)
    if "sheetFormatPr" in parts:
        node = parts["sheetFormatPr"]
        _empty(node, ("baseColWidth", "defaultRowHeight", "defaultColWidth", DESCENT))
    if "pageMargins" in parts:
        _empty(parts["pageMargins"], ("left", "right", "top", "bottom", "header", "footer"))
    if "sheetViews" in parts:
        views = parts["sheetViews"]
        _attrs(views)
        view = _unique(views, ("sheetView",)).get("sheetView")
        if view is not None:
            _attrs(view, ("workbookViewId", "tabSelected", "zoomScale", "zoomScaleNormal", "topLeftCell"))
            selections = _unique(view, ("selection",))
            if "selection" in selections:
                _empty(selections["selection"], ("activeCell", "sqref", "activeCellId"))


def _sheet_rows(root: ET.Element, shared: tuple[str, ...]) -> tuple[tuple[str, ...], tuple[tuple[Cell, ...], ...]]:
    _root(root, "worksheet")
    _attrs(root, (MC_IGNORABLE, XR_UID))
    parts = _unique(root, ("sheetPr", "dimension", "sheetViews", "sheetFormatPr", "sheetData", "pageMargins"))
    _worksheet_metadata(parts)
    data = parts.get("sheetData")
    if data is None:
        raise ValueError("XLSX worksheet must have a header row")
    _attrs(data)
    rows = []
    headers = ()
    previous_row = 0
    for node in _children(data):
        _root(node, "row")
        _attrs(node, ("r", "spans", DESCENT))
        row_ref = node.get("r", str(previous_row + 1))
        if not re.fullmatch(r"[1-9][0-9]{0,4}", row_ref):
            raise ValueError("invalid XLSX row number")
        row_number = int(row_ref)
        if row_number <= previous_row or row_number > MAX_ROWS + 1 or (not rows and row_number != 1):
            raise ValueError("XLSX row numbers are out of order, exceed the row limit, or omit the header")
        check_dimensions(len(headers), row_number - 1)
        row = []
        for child in _children(node):
            _root(child, "c")
            column, expected_row = _coordinate(child.get("r")) if "r" in child.attrib else (len(row) + 1, row_number)
            if expected_row != row_number or not len(row) < column <= (len(headers) or MAX_COLUMNS):
                raise ValueError("XLSX cell column is duplicated, out of order, or outside the header")
            row.extend((MISSING,) * (column - len(row) - 1))
            row.append(_cell(child, shared))
        if row_number == 1:
            if any(cell.kind != "text" for cell in row):
                raise ValueError("XLSX header row must contain only nonempty text column names")
            headers = tuple(_decode_xstring(cell.value) for cell in row)
            check_headers(headers)
        else:
            rows.extend(((MISSING,) * len(headers),) * (row_number - previous_row - 1))
            row.extend((MISSING,) * (len(headers) - len(row)))
        rows.append(tuple(row))
        previous_row = row_number
    if not rows:
        raise ValueError("XLSX worksheet must have a header row")
    return headers, tuple(rows)


def _letters(index: int) -> str:
    result = ""
    while index:
        index, digit = divmod(index - 1, 26)
        result = chr(ord("A") + digit) + result
    return result


def _text_xml(value: str) -> str:
    escaped = escape(value, {"\r": "&#13;"})
    return f'<t xml:space="preserve">{escaped}</t>'


VALUE_TYPES = {"number": "n", "boolean": "b", "date": "d", "error": "e"}


def _cell_xml(cell: Cell) -> str:
    if cell.kind == "blank":
        return "/>"
    if cell.kind == "text":
        return f' t="inlineStr"><is>{_text_xml(cell.value)}</is></c>'
    return f' t="{VALUE_TYPES[cell.kind]}"><v>{cell.value}</v></c>'


def _render(name: str, rows: Sequence[tuple[Cell, ...]]) -> bytes:
    sheet = io.BytesIO()
    sheet.write(f'<worksheet xmlns="{SS}"><sheetData>'.encode("utf-8"))
    strings = io.BytesIO()
    strings.write(f'<sst xmlns="{SS}">'.encode("utf-8"))
    shared = {}
    columns = tuple(_letters(index) for index in range(1, len(rows[0]) + 1))
    for number, row in enumerate(rows, start=1):
        sheet.write(f'<row r="{number}">'.encode("ascii"))
        for column, cell in zip(columns, row):
            if cell == MISSING:
                continue
            if cell.shared:
                index = shared.get(cell.value)
                if index is None:
                    index = len(shared)
                    shared[cell.value] = index
                    strings.write(f"<si>{_text_xml(cell.value)}</si>".encode("utf-8"))
                payload = f' t="s"><v>{index}</v></c>'
            else:
                payload = _cell_xml(cell)
            sheet.write((f'<c r="{column}{number}"' + payload).encode("utf-8"))
            if sheet.tell() + strings.tell() > MAX_XML_BYTES - 4096:
                raise ValueError("rendered XLSX exceeds the expanded size limit")
        sheet.write(b"</row>")
    sheet.write(b"</sheetData></worksheet>")

    shared_override = ""
    shared_rel = ""
    if shared:
        shared_override = (
            f'<Override PartName="/xl/sharedStrings.xml" ContentType="{PREFIX}spreadsheetml.sharedStrings+xml"/>'
        )
        shared_rel = f'<Relationship Id="rId2" Type="{OFFICE}/sharedStrings" Target="sharedStrings.xml"/>'
    parts = {
        "[Content_Types].xml": (
            f'<Types xmlns="{CONTENT}"><Default Extension="rels" ContentType="{REL_CONTENT}"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{PREFIX}spreadsheetml.sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{PREFIX}spreadsheetml.worksheet+xml"/>'
            f"{shared_override}</Types>"
        ).encode("utf-8"),
        "_rels/.rels": (
            f'<Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>'
        ).encode("utf-8"),
        "xl/workbook.xml": (
            f'<workbook xmlns="{SS}" xmlns:r="{OFFICE}"><sheets><sheet name={quoteattr(name)} '
            'sheetId="1" r:id="rId1"/></sheets></workbook>'
        ).encode("utf-8"),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" Type="{OFFICE}/worksheet" '
            f'Target="worksheets/sheet1.xml"/>{shared_rel}</Relationships>'
        ).encode("utf-8"),
        "xl/worksheets/sheet1.xml": sheet.getvalue(),
    }
    if shared:
        strings.write(b"</sst>")
        parts["xl/sharedStrings.xml"] = strings.getvalue()
    if sum(map(len, parts.values())) > MAX_XML_BYTES:
        raise ValueError("rendered XLSX exceeds the expanded size limit")

    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path, contents in parts.items():
            member = zipfile.ZipInfo(path)
            member.create_system = 0
            member.external_attr = 0x20
            archive.writestr(member, contents, compress_type=zipfile.ZIP_DEFLATED, compresslevel=6)
    result = output.getvalue()
    if len(result) > MAX_INPUT_BYTES:
        raise ValueError("rendered XLSX exceeds the file size limit")
    return result


@dataclass(frozen=True)
class _XlsxTable:
    headers: tuple[str, ...]
    name: str
    rows: tuple[tuple[Cell, ...], ...]

    @property
    def row_count(self) -> int:
        return len(self.rows) - 1

    def render(self, indices: Sequence[int]) -> bytes:
        indices = check_indices(indices, self.row_count)
        return _render(self.name, [self.rows[0], *(self.rows[index + 1] for index in indices)])

    def column_types(self, indices: Sequence[int]) -> tuple[tuple[str, ...], ...]:
        indices = check_indices(indices, self.row_count)
        kinds = [set() for _ in self.headers]
        for index in indices:
            for observed, cell in zip(kinds, self.rows[index + 1]):
                observed.add(cell.kind)
        return tuple(tuple(sorted(observed)) for observed in kinds)


def read_xlsx(data: bytes) -> _XlsxTable:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = _check_members(archive)
            root_parts = _relationships(_read_part(archive, "_rels/.rels"), ROOT_PARTS, "")
            book_parts = _relationships(_read_part(archive, "xl/_rels/workbook.xml.rels"), WORKBOOK_PARTS, "xl/")
            if f"{OFFICE}/officeDocument" not in root_parts or f"{OFFICE}/worksheet" not in book_parts:
                raise ValueError("XLSX must contain one workbook and one worksheet")
            expected = {path: ROOT_PARTS[kind][1] for kind, (_, path) in root_parts.items()}
            expected.update({path: WORKBOOK_PARTS[kind][1] for kind, (_, path) in book_parts.items()})
            if names != ADMIN.union(expected):
                raise ValueError("XLSX archive contains missing, unreferenced, or unsupported parts")
            _content_types(_read_part(archive, "[Content_Types].xml"), expected)
            _discard_metadata(archive, names)
            if "xl/styles.xml" in names:
                _default_styles(_read_part(archive, "xl/styles.xml"))
            shared = _shared_strings(_read_part(archive, "xl/sharedStrings.xml")) if "xl/sharedStrings.xml" in names else ()
            sheet_id, sheet_path = book_parts[f"{OFFICE}/worksheet"]
            name = _sheet_name(_read_part(archive, "xl/workbook.xml"), sheet_id)
            headers, rows = _sheet_rows(_read_part(archive, sheet_path), shared)
    except (EOFError, OSError, RuntimeError, struct.error, UnicodeError, zipfile.BadZipFile, zlib.error) as exc:
        raise ValueError("invalid XLSX ZIP archive") from exc
    return _XlsxTable(headers, name, rows)
