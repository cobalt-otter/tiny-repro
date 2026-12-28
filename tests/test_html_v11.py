"""HTML summary safety, bundle rollback and search field compatibility tests."""

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from tinyrepro.cli import write_bundle
from tinyrepro.report import render_html

ROOT = Path(__file__).resolve().parents[1]


class HtmlV11Tests(unittest.TestCase):
    def test_reduction_bundle_includes_safe_html_and_new_search_field(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            run = subprocess.run(
                [sys.executable, "-B", "-m", "tinyrepro", str(ROOT / "examples/survey.csv"),
                 "--out", str(out), "--key", "response_id", "--signature", "SURVEY_CODE_COLLISION",
                 "--", sys.executable, str(ROOT / "examples/check_import.py"), "{input}"],
                cwd=ROOT, capture_output=True, text=True, timeout=120,
            )
            self.assertEqual(run.returncode, 0, run.stderr)
            names = sorted(p.name for p in out.iterdir())
            self.assertEqual(names, ["reduced.csv", "report.html", "report.json"])
            html_text = (out / "report.html").read_text(encoding="utf-8")
            self.assertIn("Content-Security-Policy", html_text)
            self.assertNotIn("<script", html_text.lower())
            self.assertNotIn(str(ROOT), html_text)
            self.assertNotIn(str(Path.cwd()), html_text)
            report = json.loads((out / "report.json").read_text(encoding="utf-8"))
            self.assertIn("exhausted_without_uncertainty", report["search"])
            self.assertEqual(report["search"]["exhausted_without_uncertainty"],
                             report["search"]["one_row_minimal_verified"])
            self.assertEqual(report["version"], "1.1.0")

    def test_html_escapes_script_markup(self):
        report = {
            "version": "1.1.0", "signature": "<script>alert(1)</script>",
            "before": {"rows": 3, "bytes": 100, "sha256": "a" * 64},
            "after": {"rows": 2, "bytes": 80, "sha256": "b" * 64},
            "original_data_row_numbers": [1, 3],
            "schema": {"headers": ["id<script>", "v"]},
            "search": {"stop": "exhausted", "checks": 9, "max_checks": 128,
                       "outcomes": {"match": 9}, "one_row_minimal_verified": True},
        }
        text = render_html(report)
        self.assertNotIn("<script>alert", text)
        self.assertIn("&lt;script&gt;", text)
        self.assertIn("id&lt;script&gt;", text)

    def test_three_file_bundle_rolls_back_on_late_failure(self):
        with tempfile.TemporaryDirectory() as tmp:
            directory = Path(tmp) / "bundle"
            with self.assertRaises(TypeError):
                write_bundle(directory, "reduced.csv", b"a,b\n1,2\n", b"{}\n", 123)  # type: ignore[arg-type]
            self.assertFalse(directory.exists())

    def test_verify_only_writes_no_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            before = sorted(os.listdir(tmp))
            run = subprocess.run(
                [sys.executable, "-B", "-m", "tinyrepro", str(ROOT / "examples/survey.csv"),
                 "--verify-only", "--signature", "SURVEY_CODE_COLLISION",
                 "--", sys.executable, str(ROOT / "examples/check_import.py"), "{input}"],
                cwd=tmp, capture_output=True, text=True, timeout=60,
                env={**os.environ, "PYTHONPATH": str(ROOT)},
            )
            self.assertEqual(run.returncode, 0, run.stderr)
            self.assertEqual(sorted(os.listdir(tmp)), before)


if __name__ == "__main__":
    unittest.main()
