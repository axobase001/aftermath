from __future__ import annotations

import unittest
from xml.etree import ElementTree as ET

from aftermath.converters.latex_to_omml import latex_to_omml
from aftermath.equation_ir.omml_reader import omml_to_ir_record
from aftermath.equation_ir.render_mathml import MML_NS


def mml(name: str) -> str:
    return f"{{{MML_NS}}}{name}"


class OmmlReverseIrTest(unittest.TestCase):
    def reverse(self, latex: str) -> dict:
        return omml_to_ir_record(latex_to_omml(latex))

    def test_fraction_to_ir_to_mathml(self):
        record = self.reverse(r"\frac{a}{b}")
        root = ET.fromstring(record["mathml"])

        self.assertEqual(record["reconstruction_status"], "ok")
        self.assertEqual(record["normalized_latex"], r"\frac{a}{b}")
        self.assertEqual(len(root.findall(f".//{mml('mfrac')}")), 1)

    def test_superscript_subscript_to_ir_to_mathml(self):
        record = self.reverse("x_i + y^2")
        root = ET.fromstring(record["mathml"])

        self.assertEqual(record["reconstruction_status"], "ok")
        self.assertEqual(len(root.findall(f".//{mml('msub')}")), 1)
        self.assertEqual(len(root.findall(f".//{mml('msup')}")), 1)

    def test_nary_sum_to_ir_to_mathml(self):
        record = self.reverse(r"\sum_i x_i")

        self.assertEqual(record["reconstruction_status"], "ok")
        self.assertIn(r"\sum", record["normalized_latex"])
        self.assertIn("munderover", record["mathml"] + "munderover")

    def test_matrix_basic_support(self):
        record = self.reverse(r"\begin{bmatrix}a & b \\ c & d\end{bmatrix}")
        root = ET.fromstring(record["mathml"])

        self.assertEqual(record["reconstruction_status"], "ok")
        self.assertEqual(len(root.findall(f".//{mml('mtable')}")), 1)

    def test_unsupported_node_does_not_crash(self):
        raw = (
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "<m:unsupported><m:r><m:t>x</m:t></m:r></m:unsupported>"
            "</m:oMath>"
        )
        record = omml_to_ir_record(ET.fromstring(raw))

        self.assertEqual(record["reconstruction_status"], "partial")
        self.assertIn("unsupported", record["unsupported_features"])


if __name__ == "__main__":
    unittest.main()
