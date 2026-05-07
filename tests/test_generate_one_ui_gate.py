from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.adapters.mathtype_ui import word_ole_driver


class GenerateOneUiGateTest(unittest.TestCase):
    def test_generate_one_ui_failure_does_not_create_fake_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "one.docx"
            report_path = Path(tmp) / "one.report.json"

            with patch.object(word_ole_driver, "run_clipboard_payload", return_value={
                "payload_name": "plain_latex",
                "automation": {
                    "mathtype_window_found": True,
                    "saved": False,
                    "error": "MathType editor did not close",
                },
            }):
                report = word_ole_driver.generate_one_ui(
                    output,
                    latex=r"\frac{a}{b}",
                    report_path=report_path,
                )

            self.assertEqual(report["status"], "failed")
            self.assertIsNone(report["output_path"])
            self.assertFalse(output.exists())
            self.assertTrue(report_path.exists())
            self.assertIn("No clipboard payload produced", " ".join(report["notes"]))

    def test_generate_one_ui_requires_verified_nonempty_object(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            output = base / "one.docx"

            def fake_run_clipboard_payload(payload: dict, candidate_docx: Path, timeout: int = 120) -> dict:
                candidate_docx.write_bytes(b"fake docx bytes")
                return {
                    "payload_name": payload["name"],
                    "payload_kind": payload["kind"],
                    "automation": {"mathtype_window_found": True, "saved": True},
                }

            with (
                patch.object(word_ole_driver, "run_clipboard_payload", side_effect=fake_run_clipboard_payload),
                patch.object(word_ole_driver, "verify_output", return_value={
                    "status": "valid",
                    "can_open": True,
                    "object_nonempty_count": 1,
                    "suspicious_empty_ole_count": 0,
                }),
            ):
                report = word_ole_driver.generate_one_ui(output, latex=r"\frac{a}{b}")

            self.assertEqual(report["status"], "success")
            self.assertEqual(report["selected_payload"], "plain_latex")
            self.assertTrue(output.exists())


if __name__ == "__main__":
    unittest.main()
