from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.adapters.mathtype_ui import word_ole_driver


class RepairOutputTest(unittest.TestCase):
    def test_repair_output_processes_only_selected_equations_and_writes_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            input_docx = base / "partial.docx"
            input_docx.write_bytes(b"fake")
            output_docx = base / "repaired.docx"
            report_json = base / "repair.json"

            selected = [
                {"equation_index": 46, "target_omath_index": 1, "latex": "W"},
                {"equation_index": 51, "target_omath_index": 2, "latex": "Y"},
            ]

            def fake_replace(input_path, output_path, equations, timeout=300):
                output_path.write_bytes(b"repaired")
                self.assertEqual([item["equation_index"] for item in equations], [46, 51])
                return {
                    "converted_count": 2,
                    "failed_count": 0,
                    "records": [
                        {
                            "equation_index": 46,
                            "target_omath_index": 1,
                            "status": "converted",
                            "replacement_strategy": "temp_doc_copy_paste",
                            "strategy_attempts": [{"strategy": "v0.4.2_default", "status": "failed"}],
                        },
                        {
                            "equation_index": 51,
                            "target_omath_index": 2,
                            "status": "converted",
                            "replacement_strategy": "temp_doc_copy_paste",
                            "strategy_attempts": [{"strategy": "temp_doc_copy_paste", "status": "success"}],
                        },
                    ],
                }

            with (
                patch.object(word_ole_driver, "resolve_repair_equations", return_value=selected),
                patch.object(word_ole_driver, "replace_doc_omaths_ui", side_effect=fake_replace),
                patch.object(word_ole_driver, "verify_output", side_effect=[
                    {"status": "valid", "omaths": 2, "mathtype_like_count": 71},
                    {"status": "valid", "omaths": 0, "mathtype_like_count": 73},
                ]),
            ):
                report = word_ole_driver.repair_output_ui(
                    input_docx,
                    output_docx,
                    equations=[46, 51],
                    report_path=report_json,
                )

            self.assertEqual(report["status"], "success")
            self.assertEqual(report["summary"]["converted"], 2)
            self.assertTrue(output_docx.exists())
            self.assertTrue(report_json.exists())
            saved = json.loads(report_json.read_text(encoding="utf-8"))
            self.assertEqual(saved["records"][0]["replacement_strategy"], "temp_doc_copy_paste")

    def test_repair_output_preserves_omml_when_replacement_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            input_docx = base / "partial.docx"
            input_docx.write_bytes(b"fake")
            output_docx = base / "repaired.docx"

            selected = [{"equation_index": 46, "target_omath_index": 1, "latex": "W"}]

            with (
                patch.object(word_ole_driver, "resolve_repair_equations", return_value=selected),
                patch.object(word_ole_driver, "replace_doc_omaths_ui", return_value={
                    "converted_count": 0,
                    "failed_count": 1,
                    "records": [
                        {
                            "equation_index": 46,
                            "target_omath_index": 1,
                            "status": "preserved",
                            "replacement_strategy": "preserved",
                            "strategy_attempts": [{"strategy": "delete_first_anchor_insert", "status": "failed"}],
                            "error": "safe replacement failed",
                        }
                    ],
                }),
                patch.object(word_ole_driver, "verify_output", return_value={
                    "status": "valid",
                    "omaths": 1,
                    "mathtype_like_count": 71,
                }),
            ):
                report = word_ole_driver.repair_output_ui(input_docx, output_docx, equations=[46])

            self.assertEqual(report["status"], "failed")
            self.assertEqual(report["summary"]["preserved"], 1)
            self.assertEqual(report["records"][0]["status"], "preserved")


if __name__ == "__main__":
    unittest.main()
