from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.adapters.mathtype_ui import word_ole_driver


class RangeSafeReplacementTest(unittest.TestCase):
    def test_resolve_repair_equations_maps_original_indexes_to_remaining_omath_order(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            input_docx = base / "partial.docx"
            input_docx.write_bytes(b"fake")
            report = base / "partial.report.json"
            report.write_text(
                """{
                  "per_equation": [
                    {"equation_index": 46, "paragraph_index": 256, "replacement_status": "failed", "latex": "W"},
                    {"equation_index": 51, "paragraph_index": 260, "replacement_status": "failed", "latex": "Y"},
                    {"equation_index": 52, "paragraph_index": 261, "replacement_status": "converted", "latex": "Z"}
                  ]
                }""",
                encoding="utf-8",
            )

            with patch("aftermath.reverse.reverse_docx_to_ir", return_value={
                "equations": [
                    {"equation_index": 1, "paragraph_index": 256, "original_hash": "a"},
                    {"equation_index": 2, "paragraph_index": 260, "original_hash": "b"},
                ]
            }):
                resolved = word_ole_driver.resolve_repair_equations(input_docx, equations=[46, 51])

            self.assertEqual([item["equation_index"] for item in resolved], [46, 51])
            self.assertEqual([item["target_omath_index"] for item in resolved], [1, 2])
            self.assertEqual([item["latex"] for item in resolved], ["W", "Y"])

    def test_replacement_script_contains_surgical_fallback_strategies(self):
        script = word_ole_driver.REPLACE_DOC_SCRIPT

        self.assertIn("Try-DefaultInsertThenDelete", script)
        self.assertIn("Try-DeleteFirstAnchorInsert", script)
        self.assertIn("Try-TempDocCopyPaste", script)
        self.assertIn("Try-ParagraphLocalRebuild", script)
        self.assertIn("delete_would_swallow_inserted_object", script)


if __name__ == "__main__":
    unittest.main()
