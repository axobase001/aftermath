from __future__ import annotations

import unittest
from pathlib import Path
from unittest.mock import patch

from aftermath.adapters.mathtype_official import adapter


class MathTypeProbeTest(unittest.TestCase):
    def test_probe_non_windows_fails_gracefully(self):
        with patch.object(adapter.platform, "system", return_value="Linux"):
            report = adapter.probe_mathtype()

        self.assertFalse(report["windows"])
        self.assertFalse(report["word_com_available"])
        self.assertEqual(report["recommended_engine"], "unavailable")
        self.assertIn("Windows-only", report["errors"][0])

    def test_probe_without_word_com_fails_gracefully(self):
        with (
            patch.object(adapter.platform, "system", return_value="Windows"),
            patch.object(adapter, "run_word_probe", return_value={
                "word_com_available": False,
                "ole_classes": {},
                "errors": ["Word COM probe failed"],
            }),
            patch.object(adapter, "probe_installed_files", return_value={"mathtype_install_path": None}),
            patch.object(adapter, "inspect_word_addin_template", return_value={
                "word_addin_available": False,
                "word_addin_path": None,
                "word_addin_convert_command_detected": False,
                "word_addin_convert_macro": None,
                "official_bulk_convert_available": False,
            }),
        ):
            report = adapter.probe_mathtype()

        self.assertTrue(report["windows"])
        self.assertFalse(report["word_com_available"])
        self.assertFalse(report["mathtype_installed"])
        self.assertFalse(report["ole_class_available"])
        self.assertEqual(report["recommended_engine"], "unavailable")

    def test_probe_detects_registered_class_but_no_engine(self):
        with (
            patch.object(adapter.platform, "system", return_value="Windows"),
            patch.object(adapter, "run_word_probe", return_value={
                "word_com_available": True,
                "word_version": "16.0",
                "word_build": "test",
                "ole_classes": {"Equation.DSMT4": True},
                "per_equation_ole_insert_available": False,
            }),
            patch.object(adapter, "probe_installed_files", return_value={"mathtype_install_path": str(Path("MathType.exe"))}),
            patch.object(adapter, "inspect_word_addin_template", return_value={
                "word_addin_available": True,
                "word_addin_path": str(Path("MathType Commands 2016.dotm")),
                "word_addin_convert_command_detected": True,
                "word_addin_convert_macro": "MTCommand_OnConvertEquations",
                "official_bulk_convert_available": False,
            }),
        ):
            report = adapter.probe_mathtype()

        self.assertTrue(report["mathtype_installed"])
        self.assertTrue(report["ole_class_available"])
        self.assertEqual(report["ole_class_type"], "Equation.DSMT4")
        self.assertEqual(report["recommended_engine"], "unavailable")
        self.assertFalse(report["official_bulk_convert_available"])


if __name__ == "__main__":
    unittest.main()
