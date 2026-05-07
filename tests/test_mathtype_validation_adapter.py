from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from aftermath.adapters.mathtype_validation import validate_batch, validate_source


def unavailable_capabilities() -> dict:
    return {
        "recommended_engine": "unavailable",
        "official_bulk_convert_available": False,
        "per_equation_ole_insert_available": False,
        "supported_imports": [],
    }


class MathTypeValidationAdapterTest(unittest.TestCase):
    def test_validation_unavailable_fails_gracefully(self):
        report = validate_source(latex=r"\frac{a}{b}", capabilities=unavailable_capabilities())

        self.assertEqual(report["status"], "invalid")
        self.assertFalse(report["mathtype_parse_ok"])
        self.assertTrue(report["local_source_parse_ok"])
        self.assertIn("unavailable", report["error_message"])

    def test_invalid_mathml_is_reported(self):
        report = validate_source(mathml="<math>", capabilities=unavailable_capabilities())

        self.assertEqual(report["status"], "invalid")
        self.assertFalse(report["local_source_parse_ok"])

    def test_validate_batch_writes_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            ir_json = base / "ir.json"
            out_json = base / "validation.json"
            ir_json.write_text(json.dumps({
                "equations": [
                    {"equation_index": 1, "mathml": "<math><mi>x</mi></math>"},
                ]
            }), encoding="utf-8")

            report = validate_batch(ir_json, out_path=out_json, capabilities=unavailable_capabilities())

            self.assertEqual(report["total"], 1)
            self.assertEqual(report["invalid_count"], 1)
            self.assertTrue(out_json.exists())
            self.assertTrue(out_json.with_suffix(".md").exists())


if __name__ == "__main__":
    unittest.main()
