import csv
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
CHECKER = EXAMPLES / "check_import.py"


class PublishedExamples(unittest.TestCase):
    def test_zipapp_and_both_bundled_import_checks(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp)
            archive = work / "tinyrepro.pyz"
            self.command(work, sys.executable, ROOT / "tools/build_zipapp.py", archive)
            second = work / "again.pyz"
            self.command(work, sys.executable, ROOT / "tools/build_zipapp.py", second)
            self.assertEqual(archive.read_bytes(), second.read_bytes())
            with ZipFile(archive) as built:
                self.assertIn("THIRD_PARTY.md", built.namelist())
            cases = [("survey.csv", "response_id", "SURVEY_CODE_COLLISION"),
                     ("inventory.xlsx", "item_id", "STOCK_UNIT_CONFLICT")]
            for name, key, target in cases:
                with self.subTest(name=name):
                    output = work / (name + "-result")
                    source = EXAMPLES / name
                    source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
                    self.command(work, sys.executable, archive, source, "--out", output,
                                 "--key", key, "--signature", target, "--",
                                 sys.executable, CHECKER, "{input}")
                    report = json.loads((output / "report.json").read_text(encoding="utf-8"))
                    self.assertEqual(report["before"]["sha256"], source_hash)
                    self.assertEqual(report["before"]["rows"], 8)
                    self.assertEqual(report["after"]["rows"], 2)
                    self.assertEqual(report["schema"]["keys"], [key])
                    reduced = output / ("reduced" + source.suffix)
                    self.assertEqual(report["after"]["sha256"], hashlib.sha256(reduced.read_bytes()).hexdigest())
                    self.command(work, *report["rerun_argv"])
                    if source.suffix == ".csv":
                        with reduced.open(encoding="utf-8", newline="") as stream:
                            self.assertEqual([r["option_code"] for r in csv.DictReader(stream)], ["01", "1"])
                        self.assertGreater(report["search"]["outcomes"]["different"], 0)

    def command(self, cwd, *args):
        result = subprocess.run([str(a) for a in args], cwd=cwd, capture_output=True, timeout=90)
        self.assertEqual(result.returncode, 0, result.stderr.decode(errors="replace"))
