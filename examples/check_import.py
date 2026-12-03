"""Two small, independent import checks for TinyRepro's synthetic fixtures."""

import csv
import json
from pathlib import Path
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def survey(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        if reader.fieldnames != ["response_id", "option_code", "answer"]:
            return {"status": "invalid"}
        codes = [r["option_code"] for r in reader]
    if any(not c.isascii() or not c.isdigit() for c in codes):
        return {"status": "invalid"}
    # This survey import mistakenly treats option codes as integers.
    if len(set(codes)) != len({int(c) for c in codes}):
        return {"status": "fail", "signature": "SURVEY_CODE_COLLISION"}
    if "01" in codes and "1" not in codes:
        return {"status": "fail", "signature": "SURVEY_REFERENCE_MISSING"}
    return {"status": "pass"}


def inventory(path):
    # Intentionally scoped to the bundled plain-sheet example. The demo checker
    # is independent of the minimizer's parser and reads actual OOXML cell types.
    namespace = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with ZipFile(path) as book:
        sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
    rows = []
    for row in sheet.findall(f"{namespace}sheetData/{namespace}row"):
        values = []
        for cell in row.findall(f"{namespace}c"):
            kind = cell.get("t", "n")
            text = ("".join(cell.itertext()) if kind == "inlineStr"
                    else cell.findtext(f"{namespace}v"))
            values.append((kind, text))
        rows.append(values)
    if not rows or rows[0] != [("inlineStr", n) for n in ("item_id", "unit", "amount", "active")]:
        return {"status": "invalid"}
    units = {}
    for row in rows[1:]:
        if [k for k, _ in row] != ["inlineStr", "inlineStr", "n", "b"]:
            return {"status": "invalid"}
        item, unit, amount, active = [v for _, v in row]
        if active == "1" and float(amount) > 0:
            units.setdefault(item, set()).add(unit)
    if any(len(values) > 1 for values in units.values()):
        return {"status": "fail", "signature": "STOCK_UNIT_CONFLICT"}
    return {"status": "pass"}


if __name__ == "__main__":
    path = Path(sys.argv[1])
    result = survey(path) if path.suffix == ".csv" else inventory(path)
    print(json.dumps(result))
