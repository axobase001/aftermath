from __future__ import annotations

import unittest
from xml.etree import ElementTree as ET

from aftermath.converters.latex_to_omml import latex_to_omml
from aftermath.converters.omml_to_mathml import MML_NS, omml_to_mathml


def mml(name: str) -> str:
    return f"{{{MML_NS}}}{name}"


class OmmlToMathmlTest(unittest.TestCase):
    def parse_mathml(self, latex: str) -> ET.Element:
        return ET.fromstring(omml_to_mathml(latex_to_omml(latex)))

    def test_fraction_converts_to_mfrac(self):
        root = self.parse_mathml(r"\frac{a}{b}")

        self.assertEqual(root.tag, mml("math"))
        self.assertEqual(len(root.findall(f".//{mml('mfrac')}")), 1)

    def test_scripts_convert_to_mathml_script_nodes(self):
        root = self.parse_mathml("x_i + y^2")

        self.assertEqual(len(root.findall(f".//{mml('msub')}")), 1)
        self.assertEqual(len(root.findall(f".//{mml('msup')}")), 1)

    def test_matrix_converts_to_mtable(self):
        root = self.parse_mathml(r"\begin{bmatrix}a & b \\ c & d\end{bmatrix}")

        self.assertEqual(len(root.findall(f".//{mml('mtable')}")), 1)
        self.assertEqual(len(root.findall(f".//{mml('mtr')}")), 2)
        self.assertEqual(len(root.findall(f".//{mml('mtd')}")), 4)


if __name__ == "__main__":
    unittest.main()
