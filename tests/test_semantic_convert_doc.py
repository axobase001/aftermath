from __future__ import annotations

import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.semantic_convert import semantic_convert_doc


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def invalid_validation(**kwargs) -> dict:
    return {
        "status": "invalid",
        "error_message": "mathtype validation unavailable",
        "mathtype_parse_ok": False,
    }


class SemanticConvertDocTest(unittest.TestCase):
    def fixture(self, name: str) -> Path:
        return Path(__file__).resolve().parent / "fixtures" / name

    def test_dry_run_does_not_modify_file_or_create_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("omml_only.docx")
            output_docx = Path(tmp) / "out.docx"
            report_json = Path(tmp) / "report.json"
            before = sha256(input_docx)

            with patch("aftermath.semantic_convert.validate_source", side_effect=invalid_validation):
                report = semantic_convert_doc(input_docx, output_docx, report_path=report_json, dry_run=True)

            self.assertEqual(before, sha256(input_docx))
            self.assertFalse(output_docx.exists())
            self.assertEqual(report["summary"]["extracted"], 1)
            self.assertTrue(report_json.exists())
            self.assertTrue(report_json.with_suffix(".md").exists())

    def test_max_equations_limits_processing(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("latex_placeholders.docx")
            patched = Path(tmp) / "patched.docx"
            # Reuse existing public patcher to make an OMML document with multiple equations.
            from aftermath.docx import patch_docx

            patch_docx(input_docx, patched)
            output_docx = Path(tmp) / "out.docx"

            with patch("aftermath.semantic_convert.validate_source", side_effect=invalid_validation):
                report = semantic_convert_doc(patched, output_docx, max_equations=1, dry_run=True)

            self.assertEqual(report["summary"]["selected"], 1)
            self.assertEqual(len(report["per_equation"]), 1)

    def test_failed_validation_preserves_omml_and_creates_no_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("omml_only.docx")
            output_docx = Path(tmp) / "out.docx"

            with patch("aftermath.semantic_convert.validate_source", side_effect=invalid_validation):
                report = semantic_convert_doc(input_docx, output_docx, dry_run=False)

            self.assertFalse(output_docx.exists())
            self.assertEqual(report["summary"]["preserved_failed"], 1)
            self.assertEqual(report["per_equation"][0]["replacement_status"], "preserved")


if __name__ == "__main__":
    unittest.main()
