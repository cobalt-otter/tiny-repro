"""Black-box checks for the TinyRepro command and checker protocol."""

import csv
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from textwrap import dedent
import unittest
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parent.parent
SIGNATURE = "synthetic/exact-code-pair"
CSV_INPUT = (
    'id,code,note\r\n'
    'discard-1,99,sample\r\n'
    'keep-a,01,"  引号 ""与"",逗号\r\n换行  "\r\n'
    'discard-2,00,""\r\n'
    'keep-b,1,"plain\rtext"\r\n'
    'discard-3,2,ordinary\r\n'
).encode("utf-8")
KEPT_CSV = [
    ["id", "code", "note"],
    ["keep-a", "01", '  引号 "与",逗号\r\n换行  '],
    ["keep-b", "1", "plain\rtext"],
]

CHECKER_SETUP = f"""\
import csv
import json
from pathlib import Path
import sys
import time

SIGNATURE = {SIGNATURE!r}
path = Path(sys.argv[-1])

def emit(status, signature=None):
    response = {{"status": status}}
    if signature is not None:
        response["signature"] = signature
    print(json.dumps(response))

def read_csv():
    with path.open(encoding="utf-8", newline="") as file:
        return list(csv.reader(file))
"""

SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_RELS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XLSX_PARTS = {
    "[Content_Types].xml": """\
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>""",
    "_rels/.rels": f"""\
<Relationships xmlns="{PACKAGE_RELS_NS}">
  <Relationship Id="rId1" Type="{OFFICE_RELS_NS}/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""",
    "xl/workbook.xml": f"""\
<workbook xmlns="{SHEET_NS}" xmlns:r="{OFFICE_RELS_NS}">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>""",
    "xl/_rels/workbook.xml.rels": f"""\
<Relationships xmlns="{PACKAGE_RELS_NS}">
  <Relationship Id="rId1" Type="{OFFICE_RELS_NS}/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>""",
}
XLSX_SHEET = f"""\
<worksheet xmlns="{SHEET_NS}">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>id</t></is></c>
      <c r="B1" t="inlineStr"><is><t>code</t></is></c>
      <c r="C1" t="inlineStr"><is><t>quantity</t></is></c>
      <c r="D1" t="inlineStr"><is><t>active</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>discard</t></is></c>
      <c r="B2" t="inlineStr"><is><t>55</t></is></c>
      <c r="C2" t="n"><v>4</v></c>
      <c r="D2" t="b"><v>1</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>keep-a</t></is></c>
      <c r="B3" t="inlineStr"><is><t>01</t></is></c>
      <c r="C3" t="n"><v>7</v></c>
      <c r="D3" t="b"><v>0</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>keep-b</t></is></c>
      <c r="B4" t="inlineStr"><is><t>1</t></is></c>
      <c r="C4" t="n"><v>7.5</v></c>
      <c r="D4" t="b"><v>1</v></c>
    </row>
  </sheetData>
</worksheet>"""
XLSX_CHECKER = """
from decimal import Decimal
from xml.etree import ElementTree as ET
from zipfile import ZipFile

with ZipFile(path) as workbook:
    names = workbook.namelist()
    sheet_name = next(
        name for name in names
        if name.startswith("xl/worksheets/") and name.count("/") == 2
        and name.endswith(".xml")
    )
    sheet = ET.fromstring(workbook.read(sheet_name))
    ns = {"m": sheet.tag.split("}")[0][1:]}
    strings = []
    if "xl/sharedStrings.xml" in names:
        shared = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
        strings = [
            "".join(text.text or "" for text in item.findall(".//m:t", ns))
            for item in shared.findall("m:si", ns)
        ]

def read_cell(cell):
    kind = cell.get("t", "n")
    value = cell.findtext("m:v", namespaces=ns)
    if kind == "inlineStr":
        text = "".join(node.text or "" for node in cell.findall(".//m:t", ns))
        return ("text", text)
    if kind == "s":
        return ("text", strings[int(value)])
    if kind == "str":
        return ("text", value)
    if kind == "b":
        return ("boolean", value)
    if kind == "n" and value is not None:
        return ("number", Decimal(value))
    return (kind, value)

rows = [
    [read_cell(cell) for cell in row.findall("m:c", ns)]
    for row in sheet.findall("m:sheetData/m:row", ns)
]
headers = [("text", name) for name in ("id", "code", "quantity", "active")]
kept = [
    [("text", "keep-a"), ("text", "01"), ("number", Decimal("7")), ("boolean", "0")],
    [("text", "keep-b"), ("text", "1"), ("number", Decimal("7.5")), ("boolean", "1")],
]
if not rows or rows[0] != headers:
    emit("invalid")
elif [row for row in rows[1:] if row[0][1].startswith("keep-")] == kept:
    emit("fail", SIGNATURE)
else:
    emit("pass")
"""


class TinyReproCLI(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix="tinyrepro acceptance ")
        self.addCleanup(temp.cleanup)
        self.scratch = Path(temp.name).resolve()
        self.source = self.scratch / "original fixture.csv"
        self.source.write_bytes(CSV_INPUT)
        self.output = self.scratch / "reduced output"
        self.checker = self.scratch / "checker script.py"

    def write_checker(self, body):
        self.checker.write_text(CHECKER_SETUP + "\n" + dedent(body), encoding="utf-8")

    def run_cli(self, *options, out=None, forwarded=(), keys=("id",)):
        args = [
            sys.executable, "-m", "tinyrepro", str(self.source),
            "--out", str(out or self.output), "--signature", SIGNATURE,
        ]
        for key in keys:
            args.extend(("--key", key))
        args.extend(options)
        return self.invoke(args, forwarded)

    def invoke(self, args, forwarded=()):
        command = args + ["--", sys.executable, str(self.checker), *forwarded, "{input}"]
        return subprocess.run(
            command, cwd=ROOT, capture_output=True, encoding="utf-8", errors="replace",
            timeout=30, check=False,
        )

    def assert_success(self, result):
        self.assertEqual(result.returncode, 0, f"{result.stdout}\n{result.stderr}")

    def assert_refused(self, result, diagnostic):
        self.assertNotEqual(result.returncode, 0, result.stdout)
        self.assertRegex(f"{result.stdout}\n{result.stderr}".lower(), diagnostic)

    def read_report(self, out=None):
        return json.loads(((out or self.output) / "report.json").read_text(encoding="utf-8"))

    def assert_report_stats(self, report, before, after, before_rows, after_rows):
        for label, data, row_count in (
            ("before", before, before_rows),
            ("after", after, after_rows),
        ):
            with self.subTest(stats=label):
                self.assertEqual(report[label]["rows"], row_count)
                self.assertEqual(report[label]["bytes"], len(data))
                self.assertEqual(report[label]["sha256"], hashlib.sha256(data).hexdigest())

    def write_xlsx(self, *, formula=False):
        self.source = self.scratch / "original fixture.xlsx"
        sheet = XLSX_SHEET
        if formula:
            sheet = sheet.replace('<c r="C2" t="n"><v>4</v>', '<c r="C2" t="n"><f>2+2</f><v>4</v>')
        with ZipFile(self.source, "w") as workbook:
            for name, contents in XLSX_PARTS.items():
                workbook.writestr(name, contents)
            workbook.writestr("xl/worksheets/sheet1.xml", sheet)

    def test_reduces_csv_with_exact_text_and_reports_both_fixtures(self):
        self.write_checker(f"""
            expected = {KEPT_CSV!r}
            rows = read_csv()
            if not rows or rows[0] != expected[0]:
                emit("invalid")
            elif [row for row in rows[1:] if row[0].startswith("keep-")] == expected[1:]:
                emit("fail", SIGNATURE)
            else:
                emit("pass")
        """)
        original_mtime = self.source.stat().st_mtime_ns
        self.assert_success(self.run_cli())
        reduced = self.output / "reduced.csv"
        with reduced.open(encoding="utf-8", newline="") as file:
            self.assertEqual(list(csv.reader(file)), KEPT_CSV)

        report = self.read_report()
        self.assert_report_stats(report, CSV_INPUT, reduced.read_bytes(), 5, 2)
        self.assertEqual(report["schema"]["headers"], ["id", "code", "note"])
        self.assertEqual(report["schema"]["keys"], ["id"])
        other_out = self.scratch / "independent repeat"
        self.assert_success(self.run_cli(out=other_out))
        self.assertEqual(reduced.read_bytes(), (other_out / "reduced.csv").read_bytes())
        self.assertEqual(self.source.read_bytes(), CSV_INPUT)
        self.assertEqual(self.source.stat().st_mtime_ns, original_mtime)

    def test_report_replays_option_like_signature(self):
        self.write_checker('emit("fail", "--timeout")')
        result = self.invoke([
            sys.executable, "-m", "tinyrepro", str(self.source),
            "--out", str(self.output), "--key", "id", "--signature=--timeout",
        ])
        self.assert_success(result)
        report = self.read_report()
        rerun = subprocess.run(
            report["rerun_argv"], cwd=report["rerun_working_directory"],
            capture_output=True, encoding="utf-8", timeout=30,
        )
        self.assert_success(rerun)
        self.assertIn("Verified the exact signature twice", rerun.stdout)

    def test_checker_gets_literal_arguments_and_disposable_copies(self):
        log = self.scratch / "workspace paths.jsonl"
        marker = "literal & | $(argument) %UNCHANGED% 确"
        self.write_checker(f"""
            assert sys.argv[1] == {marker!r}
            original = Path({str(self.source)!r}).resolve()
            candidate = path.resolve()
            workspace = Path.cwd().resolve()
            assert candidate != original and workspace != original.parent
            assert workspace in candidate.parents
            Path("checker scratch.txt").write_text("synthetic", encoding="utf-8")
            with Path(sys.argv[2]).open("a", encoding="utf-8") as file:
                print(json.dumps(str(workspace)), file=file)
            emit("fail", SIGNATURE)
        """)
        self.assert_success(self.run_cli(forwarded=(marker, str(log))))
        workspaces = log.read_text(encoding="utf-8").splitlines()
        self.assertGreaterEqual(len(workspaces), 4)
        for workspace in workspaces:
            self.assertFalse(Path(json.loads(workspace)).exists())
        with (self.output / "reduced.csv").open(encoding="utf-8", newline="") as file:
            self.assertIn("id", next(csv.reader(file)))
        self.assertEqual(self.source.read_bytes(), CSV_INPUT)

    def test_original_path_cannot_be_forwarded_as_a_checker_argument(self):
        marker = self.scratch / "ran"
        self.write_checker('Path(sys.argv[1]).touch()\nemit("fail", SIGNATURE)')
        result = self.run_cli(forwarded=(str(marker), str(self.source)))
        self.assert_refused(result, r"original|source")
        self.assertFalse(marker.exists())
        self.assertFalse(self.output.exists())
        self.assertEqual(self.source.read_bytes(), CSV_INPUT)

    def test_row_reduction_keeps_multiple_declared_keys_when_checker_ignores_them(self):
        self.source.write_bytes(b"id,note,code\nsynthetic,description,01\n")
        self.write_checker('emit("fail", SIGNATURE)')
        self.assert_success(self.run_cli(keys=("id", "code")))
        with (self.output / "reduced.csv").open(encoding="utf-8", newline="") as file:
            rows = list(csv.reader(file))
        self.assertEqual(len(rows), 1)
        self.assertEqual([header for header in rows[0] if header in ("id", "code")], ["id", "code"])
        self.assertEqual(self.read_report()["schema"]["keys"], ["id", "code"])

    def test_verify_only_uses_the_selected_signature_without_producing_output(self):
        log = self.scratch / "verification.txt"
        self.write_checker("""
            with Path(sys.argv[1]).open("a", encoding="utf-8") as file:
                file.write("checked\\n")
            emit("fail", SIGNATURE)
        """)
        args = [
            sys.executable, "-m", "tinyrepro", str(self.source),
            "--verify-only", "--signature", SIGNATURE,
        ]
        self.assert_success(self.invoke(args, (str(log),)))
        self.assertGreaterEqual(len(log.read_text(encoding="utf-8").splitlines()), 2)
        self.assertFalse(self.output.exists())
        self.assertEqual(self.source.read_bytes(), CSV_INPUT)

    def test_rejects_different_baseline_signature(self):
        self.write_checker('emit("fail", SIGNATURE + "/other")')
        result = self.run_cli()
        self.assert_refused(result, r"signature|different|reproduc")
        self.assertFalse(self.output.exists())

    def test_rejects_bogus_baseline_checker_results(self):
        for body in (
            'emit("fail", SIGNATURE)\nraise SystemExit(5)',
            'sys.stdout.buffer.write(b"\\xff")',
            'emit("fail", SIGNATURE)\nemit("fail", SIGNATURE)',
            'print("[]")',
            'emit("unexpected", SIGNATURE)',
        ):
            with self.subTest(checker_result=body):
                self.write_checker(body)
                self.assert_refused(self.run_cli(), r"checker|baseline|json|signature|reproduc")
                self.assertFalse(self.output.exists())

    def test_non_reproducing_candidates_keep_the_confirmed_fixture(self):
        self.source.write_bytes(b"id\r\none\r\ntwo\r\nthree\r\n")
        for outcome, body in (
            ("different", 'emit("fail", SIGNATURE + "/other")'),
            ("invalid", 'emit("invalid")'),
            ("inconclusive", 'emit("fail", SIGNATURE)\nraise SystemExit(4)'),
            ("pass", 'emit("pass")'),
        ):
            with self.subTest(outcome=outcome):
                self.write_checker(
                    'if len(read_csv()) == 4:\n    emit("fail", SIGNATURE)\n'
                    "else:\n    " + body.replace("\n", "\n    ")
                )
                out = self.scratch / outcome
                self.assert_success(self.run_cli("--max-checks", "10", out=out))
                report = self.read_report(out)
                self.assertEqual(report["after"]["rows"], 3)
                self.assertGreater(report["search"]["outcomes"].get(outcome, 0), 0)

    def test_timed_out_candidate_never_becomes_the_result(self):
        self.source.write_bytes(b"id\r\none\r\ntwo\r\n")
        self.write_checker("""
            if len(read_csv()) < 3:
                time.sleep(3)
            emit("fail", SIGNATURE)
        """)
        self.assert_success(self.run_cli("--timeout", "1", "--max-checks", "7"))
        report = self.read_report()
        self.assertEqual(report["after"]["rows"], 2)
        self.assertGreater(report["search"]["outcomes"].get("timeout", 0), 0)

    def test_checker_process_count_stays_within_budget(self):
        self.source.write_bytes(b"id\n" + b"".join(f"row-{i}\n".encode() for i in range(64)))
        log = self.scratch / "checks.txt"
        self.write_checker("""
            with Path(sys.argv[1]).open("a", encoding="utf-8") as file:
                file.write("called\\n")
            if len(read_csv()) == 65:
                emit("fail", SIGNATURE)
            else:
                emit("pass")
        """)
        self.assert_success(self.run_cli("--max-checks", "6", forwarded=(str(log),)))
        search = self.read_report()["search"]
        count = len(log.read_text(encoding="utf-8").splitlines())
        self.assertEqual(search["checks"], count)
        self.assertEqual(search["max_checks"], 6)
        self.assertLessEqual(count, 6)
        self.assertEqual(search["stop"], "budget")

    def test_rechecks_baseline_and_refuses_an_unstable_result(self):
        log = self.scratch / "checks.txt"
        self.write_checker("""
            log = Path(sys.argv[1])
            first = not log.exists()
            with log.open("a", encoding="utf-8") as file:
                file.write("called\\n")
            if first:
                emit("fail", SIGNATURE)
            else:
                emit("pass")
        """)
        self.assert_refused(
            self.run_cli(forwarded=(str(log),)),
            r"baseline|stable|signature|reproduc",
        )
        self.assertGreaterEqual(len(log.read_text(encoding="utf-8").splitlines()), 2)
        self.assertFalse(self.output.exists())

    def test_a_candidate_that_loses_its_signature_is_never_published(self):
        self.source.write_bytes(b"id\r\ndiscard\r\nkeep\r\n")
        log = self.scratch / "one-row checks.txt"
        self.write_checker("""
            ids = [row[0] for row in read_csv()[1:]]
            if ids == ["discard", "keep"]:
                emit("fail", SIGNATURE)
            elif ids == ["keep"]:
                log = Path(sys.argv[1])
                first = not log.exists()
                with log.open("a", encoding="utf-8") as file:
                    file.write("called\\n")
                if first:
                    emit("fail", SIGNATURE)
                else:
                    emit("pass")
            else:
                emit("pass")
        """)
        result = self.run_cli(forwarded=(str(log),))
        self.assertTrue(log.is_file(), f"{result.stdout}\n{result.stderr}")
        self.assertGreaterEqual(len(log.read_text(encoding="utf-8").splitlines()), 2)
        if result.returncode == 0:
            with (self.output / "reduced.csv").open(encoding="utf-8", newline="") as file:
                self.assertEqual(list(csv.reader(file)), [["id"], ["discard"], ["keep"]])
            self.assertEqual(self.read_report()["after"]["rows"], 2)
        else:
            self.assert_refused(result, r"final|stable|signature|reproduc")
            self.assertFalse(self.output.exists())
        self.assertEqual(self.source.read_bytes(), b"id\r\ndiscard\r\nkeep\r\n")

    def test_help_is_readable_on_ascii_stdout(self):
        result = subprocess.run(
            [sys.executable, "-m", "tinyrepro", "--help"], cwd=ROOT,
            capture_output=True, timeout=15, env={**os.environ, "PYTHONIOENCODING": "ascii:strict"},
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("--verify-only", result.stdout.decode("ascii"))

    def test_directory_with_table_suffix_is_not_an_input_file(self):
        self.source = self.scratch / "input folder.csv"
        self.source.mkdir()
        result = self.run_cli()
        self.assertEqual(result.returncode, 2)
        self.assertIn("input must be a regular file", result.stderr)
        self.assertFalse(self.output.exists())

    def test_invalid_schema_is_refused_before_the_checker_runs(self):
        marker = self.scratch / "ran"
        self.write_checker('Path(sys.argv[1]).touch()\nemit("fail", SIGNATURE)')
        for data, expected in (
            (b"id,id\none,two\n", r"header|duplicat"),
            (b"id,code\none\n", r"row|column|width"),
            (b"key,code\none,02\n", r"key|missing"),
            (b"id,code\none,\xff\n", r"utf|encod"),
        ):
            with self.subTest(data=data):
                self.source.write_bytes(data)
                self.assert_refused(self.run_cli(forwarded=(str(marker),)), expected)
                self.assertFalse(marker.exists())
                self.assertFalse(self.output.exists())

    def test_existing_output_paths_are_left_untouched(self):
        self.write_checker('emit("fail", SIGNATURE)')
        self.output.mkdir()
        sentinel = self.output / "reduced.csv"
        sentinel.write_bytes(b"synthetic existing file\n")
        for out in (self.output, sentinel, self.source):
            with self.subTest(path=out.name):
                self.assert_refused(self.run_cli(out=out), r"output|exist")
                self.assertEqual(sentinel.read_bytes(), b"synthetic existing file\n")
                self.assertEqual(self.source.read_bytes(), CSV_INPUT)
                self.assertEqual(list(self.output.iterdir()), [sentinel])

    def test_invalid_limits_are_refused(self):
        self.write_checker('emit("fail", SIGNATURE)')
        for options, expected in (
            (("--max-checks", "0"), r"max-checks|check"),
            (("--timeout", "nan"), r"timeout"),
            (("--timeout", "-1"), r"timeout"),
        ):
            with self.subTest(options=options):
                self.assert_refused(self.run_cli(*options), expected)
                self.assertFalse(self.output.exists())

    def test_plain_xlsx_retains_cell_types_and_exact_code_text(self):
        self.write_xlsx()
        self.write_checker(XLSX_CHECKER)
        original = self.source.read_bytes()
        self.assert_success(self.run_cli())
        reduced = self.output / "reduced.xlsx"
        rerun = subprocess.run(
            [sys.executable, str(self.checker), str(reduced)], cwd=ROOT,
            capture_output=True, encoding="utf-8", errors="replace", timeout=10, check=False,
        )
        self.assert_success(rerun)
        self.assertEqual(json.loads(rerun.stdout), {"status": "fail", "signature": SIGNATURE})
        report = self.read_report()
        self.assert_report_stats(report, original, reduced.read_bytes(), 3, 2)
        self.assertEqual(report["schema"]["headers"], ["id", "code", "quantity", "active"])
        self.assertEqual(report["schema"]["keys"], ["id"])
        self.assertEqual(self.source.read_bytes(), original)

    def test_formula_workbook_is_refused_before_the_checker_runs(self):
        self.write_xlsx(formula=True)
        marker = self.scratch / "ran"
        self.write_checker('Path(sys.argv[1]).touch()\nemit("fail", SIGNATURE)')
        self.assert_refused(self.run_cli(forwarded=(str(marker),)), r"formula")
        self.assertFalse(marker.exists())
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
