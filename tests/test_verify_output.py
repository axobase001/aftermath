from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.adapters.mathtype_ui import verification


class DummyTree:
    def getroot(self):
        return object()


class VerifyOutputTest(unittest.TestCase):
    def test_missing_output_is_invalid_and_reported(self):
        with tempfile.TemporaryDirectory() as tmp:
            missing = Path(tmp) / "missing.docx"
            report_path = Path(tmp) / "verify.json"

            report = verification.verify_output(missing, report_path=report_path)

            self.assertEqual(report["status"], "invalid")
            self.assertFalse(report["can_open"])
            self.assertIn("output file not found", report["errors"])
            self.assertTrue(report_path.exists())
            self.assertTrue(report_path.with_suffix(".md").exists())

    def test_small_embedding_is_suspicious_empty_ole(self):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "out.docx"
            output.write_bytes(b"fake")

            with (
                patch.object(verification, "read_document_xml", return_value=(DummyTree(), "")),
                patch.object(verification, "analyze_package", return_value={
                    "ole_object_count": 1,
                    "mathtype_like_count": 1,
                    "ole_objects": [{"class_type": "Equation.DSMT4"}],
                    "embedded_binary_parts": ["word/embeddings/oleObject1.bin"],
                }),
                patch.object(verification, "build_mathtype_inventory", return_value={
                    "word_com_opened": True,
                    "paragraphs_count": 1,
                    "omaths_count": 0,
                    "inline_shapes_count": 1,
                }),
                patch.object(verification, "package_part_sizes", return_value={
                    "word/embeddings/oleObject1.bin": 64,
                }),
                patch.object(verification, "broken_embedding_relationships", return_value=[]),
            ):
                report = verification.verify_output(output)

            self.assertEqual(report["status"], "suspicious_empty_ole")
            self.assertEqual(report["object_nonempty_count"], 0)
            self.assertEqual(report["suspicious_empty_ole_count"], 1)

    def test_nonempty_embedding_is_valid(self):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "out.docx"
            output.write_bytes(b"fake")

            with (
                patch.object(verification, "read_document_xml", return_value=(DummyTree(), "")),
                patch.object(verification, "analyze_package", return_value={
                    "ole_object_count": 1,
                    "mathtype_like_count": 1,
                    "ole_objects": [{"class_type": "Equation.DSMT4"}],
                    "embedded_binary_parts": ["word/embeddings/oleObject1.bin"],
                }),
                patch.object(verification, "build_mathtype_inventory", return_value={
                    "word_com_opened": True,
                    "paragraphs_count": 1,
                    "omaths_count": 0,
                    "inline_shapes_count": 1,
                }),
                patch.object(verification, "package_part_sizes", return_value={
                    "word/embeddings/oleObject1.bin": 4096,
                }),
                patch.object(verification, "broken_embedding_relationships", return_value=[]),
            ):
                report = verification.verify_output(output)

            self.assertEqual(report["status"], "valid")
            self.assertEqual(report["object_nonempty_count"], 1)
            self.assertEqual(report["suspicious_empty_ole_count"], 0)


if __name__ == "__main__":
    unittest.main()
