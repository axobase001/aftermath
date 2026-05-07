from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.adapters.mathtype_ui import window_probe


class MathTypeUiProbeTest(unittest.TestCase):
    def test_ui_probe_extracts_import_clipboard_and_close_candidates(self):
        raw_report = {
            "mathtype_window_found": True,
            "window_titles": ["MathType - equation in document"],
            "controls": [
                {"name": "Paste", "class": "Button", "type": "ControlType.Button", "automation_id": "paste"},
                {"name": "Update Document", "class": "Button", "type": "ControlType.Button", "automation_id": "update"},
            ],
            "menus": [
                {"path": "File > Update Document", "id": 403, "position": 2},
                {"path": "File > Close and Return to Document", "id": 402, "position": 3},
                {"path": "Edit > Paste", "id": 505, "position": 4},
                {"path": "Preferences > Cut and Copy Preferences > MathML", "id": 700, "position": 5},
            ],
            "errors": [],
        }

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "ui_probe.json"
            with (
                patch.object(window_probe, "office_process_ids", return_value=set()),
                patch.object(window_probe, "cleanup_new_office_processes"),
                patch.object(window_probe, "run_powershell_sta", return_value=raw_report),
            ):
                report = window_probe.ui_probe(out_path=out)

            self.assertTrue(report["mathtype_window_found"])
            self.assertTrue(out.exists())
            self.assertGreaterEqual(len(report["candidate_import_actions"]), 2)
            self.assertGreaterEqual(len(report["candidate_clipboard_actions"]), 1)
            self.assertGreaterEqual(len(report["candidate_save_close_actions"]), 2)
            saved = json.loads(out.read_text(encoding="utf-8"))
            self.assertEqual(saved["window_titles"], ["MathType - equation in document"])


if __name__ == "__main__":
    unittest.main()
