from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.semantic_convert import semantic_convert_doc


def fake_inventory(*args, **kwargs) -> dict:
    return {
        "omaths_count": 1,
        "inline_shapes_count": 0,
        "paragraphs_count": 1,
        "mathtype_like_count": 0,
    }


def fake_reverse(*args, **kwargs) -> dict:
    return {
        "total_omml": 1,
        "reconstructed_count": 1,
        "partial_count": 0,
        "failed_count": 0,
        "equations": [
            {
                "equation_index": 1,
                "paragraph_index": 1,
                "range_start": 0,
                "range_end": 10,
                "original_hash": "abc",
                "reconstruction_status": "ok",
                "normalized_latex": r"\frac{a}{b}",
                "mathml": "<math><mfrac><mi>a</mi><mi>b</mi></mfrac></math>",
                "unsupported_features": [],
            }
        ],
    }


class SemanticConvertUiGateTest(unittest.TestCase):
    def fixture(self, name: str) -> Path:
        return Path(__file__).resolve().parent / "fixtures" / name

    def test_ui_clipboard_engine_blocks_replacement_when_generate_one_gate_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("omml_only.docx")
            output_docx = Path(tmp) / "out.docx"
            report_json = Path(tmp) / "report.json"

            with (
                patch("aftermath.semantic_convert.safe_inventory", side_effect=fake_inventory),
                patch("aftermath.semantic_convert.build_mathtype_inventory", side_effect=fake_inventory),
                patch("aftermath.semantic_convert.reverse_docx_to_ir", side_effect=fake_reverse),
                patch("aftermath.semantic_convert.probe_mathtype", return_value={"recommended_engine": "ui-clipboard"}),
                patch("aftermath.semantic_convert.generate_one_ui", return_value={"status": "failed"}),
                patch("aftermath.semantic_convert.replace_doc_omaths_ui") as replace_mock,
            ):
                report = semantic_convert_doc(
                    input_docx,
                    output_docx,
                    engine="ui-clipboard",
                    report_path=report_json,
                )

            self.assertEqual(report["status"], "failed_validation_or_generation")
            self.assertFalse(output_docx.exists())
            self.assertEqual(report["summary"]["converted_to_mathtype"], 0)
            replace_mock.assert_not_called()
            self.assertTrue(report_json.exists())

    def test_ui_clipboard_success_reports_partial_preservation(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_docx = self.fixture("omml_only.docx")
            output_docx = Path(tmp) / "out.docx"

            def fake_replace(*args, **kwargs) -> dict:
                output_docx.write_bytes(b"fake")
                return {
                    "ok": True,
                    "converted_count": 0,
                    "failed_count": 1,
                    "records": [{"equation_index": 1, "status": "failed", "error": "preserved"}],
                }

            with (
                patch("aftermath.semantic_convert.safe_inventory", side_effect=fake_inventory),
                patch("aftermath.semantic_convert.build_mathtype_inventory", side_effect=fake_inventory),
                patch("aftermath.semantic_convert.reverse_docx_to_ir", side_effect=fake_reverse),
                patch("aftermath.semantic_convert.probe_mathtype", return_value={"recommended_engine": "ui-clipboard"}),
                patch("aftermath.semantic_convert.generate_one_ui", return_value={"status": "success"}),
                patch("aftermath.semantic_convert.replace_doc_omaths_ui", side_effect=fake_replace),
            ):
                report = semantic_convert_doc(input_docx, output_docx, engine="ui-clipboard")

            self.assertEqual(report["status"], "failed_validation_or_generation")
            self.assertEqual(report["summary"]["preserved_failed"], 1)
            self.assertEqual(report["per_equation"][0]["replacement_status"], "failed")


if __name__ == "__main__":
    unittest.main()
