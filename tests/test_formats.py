import io
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree

from tinyrepro.formats import load_bytes, load_table


SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

WORKBOOK = f"""<workbook xmlns="{SS}" xmlns:r="{OFFICE}">
  <workbookPr/><workbookProtection/>
  <bookViews><workbookView firstSheet="0" activeTab="0"/></bookViews>
  <sheets><sheet name="Synthetic &amp; Safe" sheetId="1" state="visible" r:id="rId1"/></sheets>
  <definedNames/><calcPr calcId="124519" fullCalcOnLoad="1"/>
</workbook>"""
SHEET = f"""<worksheet xmlns="{SS}">
  <sheetPr><outlinePr summaryBelow="1" summaryRight="1"/><pageSetUpPr/></sheetPr>
  <dimension ref="A1:E5"/>
  <sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>
  <sheetFormatPr baseColWidth="8" defaultRowHeight="15"/>
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>sku</t></is></c>
      <c r="B1" t="s"><v>0</v></c>
      <c r="C1" t="inlineStr"><is><t>flag</t></is></c>
      <c r="D1" t="inlineStr"><is><t>day</t></is></c>
      <c r="E1" t="inlineStr"><is><t>error</t></is></c>
    </row>
    <row r="2" spans="1:5">
      <c r="A2" s="0" t="s"><v>1</v></c>
      <c r="B2" t="inlineStr"><is><t xml:space="preserve"> a &amp; b&#13; </t></is></c>
      <c r="C2" t="b"><v>1</v></c>
      <c r="D2" t="d"><v>2026-12-03</v></c>
      <c r="E2" t="e"><v>#N/A</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>1.0E+0</v></c>
      <c r="B3" t="inlineStr"><is><t/></is></c>
      <c r="C3"/>
    </row>
    <row r="5"><c r="B5" t="s"><v>2</v></c></row>
  </sheetData>
  <pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>
</worksheet>"""
STRINGS = f"""<sst xmlns="{SS}" count="3" uniqueCount="4">
  <si><t>description</t></si>
  <si><t>01</t></si>
  <si><t>removed-synthetic-row</t></si>
  <si><t>orphaned-synthetic-string</t></si>
</sst>"""
STYLES = f"""<styleSheet xmlns="{SS}">
  <numFmts count="0"/>
  <fonts count="1"><font><name val="Calibri"/><family val="2"/><color theme="1"/><sz val="11"/><scheme val="minor"/></font></fonts>
  <fills count="2"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" pivotButton="0" quotePrefix="0" xfId="0"/></cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0" hidden="0"/></cellStyles>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>"""
CORE_TYPE = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
CONTENT_TYPES = f"""<Types xmlns="{CT}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"""
ROOT_REL = f"""<Relationships xmlns="{PACKAGE}">
  <Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="{CORE_TYPE}" Target="docProps/core.xml"/>
</Relationships>"""
WORKBOOK_REL = f"""<Relationships xmlns="{PACKAGE}">
  <Relationship Id="rId1" Type="{OFFICE}/worksheet" Target="/xl/worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="{OFFICE}/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId3" Type="{OFFICE}/styles" Target="styles.xml"/>
</Relationships>"""
CORE = "<cp:coreProperties xmlns:cp='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'><cp:keywords>discarded-synthetic-metadata</cp:keywords></cp:coreProperties>"


def sample_xlsx(**replacements):
    members = {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_REL,
        "xl/workbook.xml": WORKBOOK,
        "xl/_rels/workbook.xml.rels": WORKBOOK_REL,
        "xl/worksheets/sheet1.xml": SHEET,
        "xl/sharedStrings.xml": STRINGS,
        "xl/styles.xml": STYLES,
        "docProps/core.xml": CORE,
    }
    members.update(replacements)
    target = io.BytesIO()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, value in members.items():
            if value is not None:
                archive.writestr(name, value)
    return target.getvalue()


class CsvTests(unittest.TestCase):
    def test_utf8_bom_exact_records_and_types(self):
        header = b'\xef\xbb\xbf"key",label\r\n'
        first = '01," 中文, ""quote""\r\nstill "\n'.encode("utf-8")
        source = header + first + b"2,discard\r1,tail"
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "fixture.CSV"
            path.write_bytes(source)
            table = load_table(path)
            self.assertEqual(path.read_bytes(), source)
        self.assertEqual(table.headers, ("key", "label"))
        self.assertEqual(table.row_count, 3)
        self.assertEqual(table.render((0, 2)), header + first + b"1,tail")
        self.assertEqual(table.render(()), header)
        self.assertEqual(table.render((0, 1, 2)), source)
        self.assertEqual(table.column_types((0,)), (("text",), ("text",)))
        self.assertEqual(table.column_types(()), (("text",), ("text",)))
        for bad in ((2, 0), (0, 0), (3,), (-1,), (True,)):
            with self.subTest(indices=bad), self.assertRaises(ValueError):
                table.render(bad)

    def test_header_only_and_blank_text(self):
        self.assertEqual(load_bytes(b"key", ".csv").render(()), b"key")
        source = b'key\r\n""\r\n\r\n'
        table = load_bytes(source, ".CSV")
        self.assertEqual(table.row_count, 2)
        self.assertEqual(table.render((1,)), b"key\r\n\r\n")

    def test_blank_row_survives_new_cr_lf_adjacency_after_deletion(self):
        for prefix, retained in ((b"id\r", ()), (b"id\nkeep\r", (0,))):
            with self.subTest(prefix=prefix):
                source = prefix + b"discard\n\n"
                table = load_bytes(source, ".csv")
                self.assertEqual(table.render(range(table.row_count)), source)
                result = table.render(retained + (table.row_count - 1,))
                self.assertEqual(load_bytes(result, ".csv").row_count, len(retained) + 1)
                self.assertEqual(result, prefix + b"\n\n")

    def test_invalid_csv_and_unsupported_extension(self):
        for data in (b"", b"a,a\n1,2", b"a,\n1,2", b"a,b\nx", b'a,b\n1,"unfinished', b"k\n\xff", b"k\n\0"):
            with self.subTest(data=data), self.assertRaises(ValueError):
                load_bytes(data, ".csv")
        with self.assertRaisesRegex(ValueError, "format|extension"):
            load_bytes(b"key", ".xlsm")

    def test_csv_bounds(self):
        with patch("tinyrepro.formats.MAX_INPUT_BYTES", 5), self.assertRaisesRegex(ValueError, "size|byte"):
            load_bytes(b"key\n01", ".csv")
        with patch("tinyrepro.formats.MAX_COLUMNS", 1), self.assertRaisesRegex(ValueError, "column"):
            load_bytes(b"a,b\n01,1\n", ".csv")
        with patch("tinyrepro.formats.MAX_ROWS", 1), self.assertRaisesRegex(ValueError, "row"):
            load_bytes(b"a\n01\n1\n", ".csv")
        with patch("tinyrepro.formats.MAX_CELLS", 3), self.assertRaisesRegex(ValueError, "cell"):
            load_bytes(b"a,b\n01,1\n", ".csv")


class XlsxTests(unittest.TestCase):
    def test_scalar_values_compacted_rows_and_no_unused_package_values(self):
        table = load_bytes(sample_xlsx(), ".xlsx")
        self.assertEqual(table.headers, ("sku", "description", "flag", "day", "error"))
        self.assertEqual(table.row_count, 4)
        self.assertEqual(table.column_types((0, 1)),
                         (("number", "text"), ("text",), ("blank", "boolean"), ("blank", "date"), ("blank", "error")))
        self.assertEqual(table.column_types((2,)), (("blank",),) * 5)
        self.assertEqual(table.column_types(()), ((),) * 5)
        output = table.render((0, 1))
        self.assertEqual(output, table.render((0, 1)))
        self.assertEqual(load_bytes(output, ".xlsx").row_count, 2)
        self.assertEqual(load_bytes(output, ".xlsx").column_types((0, 1)), table.column_types((0, 1)))
        self.assertEqual(load_bytes(table.render(()), ".xlsx").row_count, 0)
        with zipfile.ZipFile(io.BytesIO(output)) as archive:
            all_xml = b"".join(archive.read(name) for name in archive.namelist())
            for discarded in (b"removed-synthetic-row", b"orphaned-synthetic-string", b"discarded-synthetic-metadata"):
                self.assertNotIn(discarded, all_xml)
            sheet = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            shared = ElementTree.fromstring(archive.read("xl/sharedStrings.xml"))
            workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        cells = {cell.attrib["r"]: cell for cell in sheet.findall(f".//{{{SS}}}c")}
        self.assertEqual(cells["A2"].get("t"), "s")
        self.assertEqual(cells["A2"].findtext(f".//{{{SS}}}v"), "1")
        self.assertEqual([item.text for item in shared.findall(f".//{{{SS}}}t")], ["description", "01"])
        self.assertEqual(cells["A3"].findtext(f".//{{{SS}}}v"), "1.0E+0")
        self.assertEqual(cells["B2"].findtext(f".//{{{SS}}}t"), " a & b\r ")
        self.assertEqual(cells["B3"].findtext(f".//{{{SS}}}t"), "")
        self.assertIn("C3", cells)
        self.assertNotIn("D3", cells)
        self.assertEqual(workbook.find(f".//{{{SS}}}sheet").attrib["name"], "Synthetic & Safe")
        moved = load_bytes(table.render((3,)), ".xlsx")
        self.assertEqual(moved.row_count, 1)
        self.assertEqual(moved.column_types((0,)), (("blank",), ("text",), ("blank",), ("blank",), ("blank",)))

    def test_sheet_part_with_no_numeric_suffix_and_repeatable_round_trip(self):
        source = sample_xlsx(**{
            "[Content_Types].xml": CONTENT_TYPES.replace("sheet1.xml", "sheet.xml"),
            "xl/_rels/workbook.xml.rels": WORKBOOK_REL.replace("sheet1.xml", "sheet.xml"),
            "xl/worksheets/sheet1.xml": None,
            "xl/worksheets/sheet.xml": SHEET,
        })
        candidate = load_bytes(source, ".xlsx").render((0, 1, 2, 3))
        self.assertEqual(load_bytes(candidate, ".xlsx").render((0, 1, 2, 3)), candidate)

    def test_spreadsheet_string_escapes_and_duplicate_decoded_headers(self):
        fixture = SHEET.replace("<t>sku</t>", "<t>sku_x005F_x000D_</t>")
        table = load_bytes(sample_xlsx(**{"xl/worksheets/sheet1.xml": fixture}), ".xlsx")
        self.assertEqual(table.headers[0], "sku_x000D_")
        self.assertEqual(load_bytes(table.render((0,)), ".xlsx").headers, table.headers)
        duplicate = SHEET.replace("<t>sku</t>", "<t>descr_x0069_ption</t>")
        with self.assertRaisesRegex(ValueError, "header"):
            load_bytes(sample_xlsx(**{"xl/worksheets/sheet1.xml": duplicate}), ".xlsx")

    def test_reject_unsupported_and_damaged_worksheet_features(self):
        mutations = [
            (SHEET.replace("<v>1.0E+0</v>", "<f>2-1</f><v>1</v>"), "formula"),
            (SHEET.replace('s="0"', 's="1"'), "style"),
            (SHEET.replace('r="3"', 'r="1"'), "row"),
            (SHEET.replace('r="A3"', 'r="F3"'), "column"),
            (SHEET.replace('r="C3"', 'r="A3"'), "column|cell"),
            (SHEET.replace('t="b"><v>1', 't="b"><v>2'), "boolean"),
            (SHEET.replace("2026-12-03", "2026-02-30"), "date"),
            (SHEET.replace("<v>1.0E+0</v>", "<v>1e99999</v>"), "number"),
            (SHEET.replace("<v>2</v>", "<v>200</v>"), "shared string"),
            (SHEET.replace("</worksheet>", '<mergeCells><mergeCell ref="A2:B2"/></mergeCells></worksheet>'), "mergeCells"),
            ("<!DOCTYPE worksheet []>" + SHEET, "DOCTYPE|DTD"),
            (SHEET.replace('r="5"', 'r="10002"'), "row"),
        ]
        for changed, error in mutations:
            with self.subTest(error=error), self.assertRaisesRegex(ValueError, error):
                load_bytes(sample_xlsx(**{"xl/worksheets/sheet1.xml": changed}), ".xlsx")

    def test_reject_package_parts_relationships_and_workbook_features(self):
        cases = [
            ({"xl/vbaProject.bin": b"synthetic"}, "part|macro"),
            ({"xl/worksheets/_rels/sheet1.xml.rels": b"synthetic"}, "part|relationship"),
            ({"xl/workbook.xml": WORKBOOK.replace("<definedNames/>", '<definedNames><definedName name="Range">A1</definedName></definedNames>')}, "defined name|definedNames"),
            ({"xl/workbook.xml": WORKBOOK.replace("</sheets>", f'<sheet name="Other" sheetId="2" xmlns:r="{OFFICE}" r:id="rId4"/></sheets>')}, "sheet"),
            ({"xl/workbook.xml": WORKBOOK.replace('state="visible"', 'state="hidden"')}, "visible|hidden"),
            ({"xl/_rels/workbook.xml.rels": WORKBOOK_REL.replace('Target="sharedStrings.xml"', 'Target="https://invalid.example/ignored" TargetMode="External"')}, "external"),
            ({"xl/styles.xml": STYLES.replace('numFmtId="0"', 'numFmtId="14"')}, "style"),
            ({"xl/styles.xml": STYLES.replace('val="Calibri"', 'val="Personalized"')}, "style"),
            ({"xl/sharedStrings.xml": STRINGS.replace("<t>01</t>", "<r><t>01</t></r>")}, "rich|plain"),
            ({"[Content_Types].xml": CONTENT_TYPES.replace(".sheet.main+xml", ".macroEnabled.main+xml")}, "content type|macro"),
        ]
        for changed, error in cases:
            with self.subTest(error=error), self.assertRaisesRegex(ValueError, error):
                load_bytes(sample_xlsx(**changed), ".xlsx")
        with self.assertRaisesRegex(ValueError, "ZIP|archive"):
            load_bytes(b"no zip", ".xlsx")
        duplicated = io.BytesIO(sample_xlsx())
        with zipfile.ZipFile(duplicated, "a") as archive, warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            archive.writestr("xl/workbook.xml", WORKBOOK)
        with self.assertRaisesRegex(ValueError, "duplicate"):
            load_bytes(duplicated.getvalue(), ".xlsx")

    def test_expanded_zip_and_logical_cells_are_bounded(self):
        inflated = SHEET.replace("<sheetData>", "<sheetData>" + " " * 10_000)
        with patch("tinyrepro.xlsx.MAX_XML_BYTES", 8_000), self.assertRaisesRegex(ValueError, "expand|size|byte"):
            load_bytes(sample_xlsx(**{"xl/worksheets/sheet1.xml": inflated}), ".xlsx")
        with patch("tinyrepro.formats.MAX_CELLS", 15), self.assertRaisesRegex(ValueError, "cell"):
            load_bytes(sample_xlsx(), ".xlsx")


if __name__ == "__main__":
    unittest.main()
