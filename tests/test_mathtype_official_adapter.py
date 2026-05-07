from __future__ import annotations

import hashlib
import json
import tempfile
import unittest
from pathlib import Path

from aftermath.adapters.mathtype_official.adapter import convert_doc, convert_one, select_engine


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def unavailable_capabilities() -> dict:
    return {
        "word_com_available": False,
        "mathtype_installed": False,
        "ole_class_available": False,
        "word_addin_available": False,
        "official_bulk_convert_available": False,
        "per_equation_ole_insert_available": False,
        "supported_imports": [],
        "recommended_engine": "unavailable",
        "notes": ["test unavailable capability"],
        "errors": [],
    }


class MathTypeOfficialAdapterTest(unittest.TestCase):
    def fixture(self, name: str) -> Path:
        return Path(__file__).resolve().parent / "fixtures" / name

    def test_select_engine_returns_unavailable_without_official_path(self):
        caps = unavailable_capabilities()

        self.assertEqual(select_engine(caps, "auto"), "unavailable")
        self.assertEqual(select_engine(caps, "word-addin-bulk"), "unavailable")
        self.assertEqual(select_engine(caps, "ole-per-equation"), "unavailable")

    def test_convert_doc_failure_does_not_create_output_or_modify_input(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("omml_only.docx")
            output_docx = Path(tmp) / "out.docx"
            report_json = Path(tmp) / "report.json"
            before = sha256(input_docx)

            report = convert_doc(
                input_docx,
                output_docx,
                engine="auto",
                report_path=report_json,
                capabilities=unavailable_capabilities(),
            )

            self.assertEqual(before, sha256(input_docx))
            self.assertFalse(output_docx.exists())
            self.assertEqual(report["status"], "failed")
            self.assertEqual(report["engine"], "unavailable")
            self.assertIsNone(report["output_path"])
            self.assertTrue(report_json.exists())
            self.assertTrue(report_json.with_suffix(".md").exists())

    def test_convert_doc_report_records_preserved_failure(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("omml_only.docx")
            output_docx = Path(tmp) / "out.docx"
            report_json = Path(tmp) / "report.json"

            convert_doc(
                input_docx,
                output_docx,
                report_path=report_json,
                capabilities=unavailable_capabilities(),
            )
            saved = json.loads(report_json.read_text(encoding="utf-8"))

            self.assertEqual(saved["status"], "failed")
            self.assertEqual(saved["engine"], "unavailable")
            self.assertIn("No non-interactive official MathType conversion engine", " ".join(saved["notes"]))
            self.assertIsNone(saved["output_path"])

    def test_convert_doc_rejects_overwriting_original(self):
        input_docx = self.fixture("omml_only.docx")

        with self.assertRaises(Exception):
            convert_doc(input_docx, input_docx, capabilities=unavailable_capabilities())

    def test_convert_one_failure_writes_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_docx = Path(tmp) / "one.docx"
            report_json = Path(tmp) / "one.report.json"

            report = convert_one(
                output_docx,
                latex=r"\frac{a}{b}",
                report_path=report_json,
                capabilities=unavailable_capabilities(),
            )

            self.assertEqual(report["status"], "failed")
            self.assertEqual(report["engine"], "unavailable")
            self.assertFalse(output_docx.exists())
            self.assertTrue(report_json.exists())


if __name__ == "__main__":
    unittest.main()
