from __future__ import annotations

import unittest
from xml.etree import ElementTree as ET

from aftermath.equation_ir.render_latex import render_latex
from aftermath.equation_ir.render_mathml import MML_NS, render_mathml
from aftermath.equation_ir.nodes import node


def mml(name: str) -> str:
    return f"{{{MML_NS}}}{name}"


class IrToMathmlTest(unittest.TestCase):
    def test_manual_ir_fraction_renders(self):
        ir = node("fraction", [node("identifier", value="a"), node("identifier", value="b")])
        root = ET.fromstring(render_mathml(ir))

        self.assertEqual(len(root.findall(f".//{mml('mfrac')}")), 1)
        self.assertEqual(render_latex(ir), r"\frac{a}{b}")

    def test_manual_ir_cases_renders_latex_cases(self):
        matrix = node("matrix", rows=[
            [node("identifier", value="x"), node("operator", value=">"), node("number", value="0")],
            [node("operator", value="-"), node("identifier", value="x")],
        ])
        ir = node("fence", open="{", close="", body=matrix)

        self.assertIn(r"\begin{cases}", render_latex(ir))


if __name__ == "__main__":
    unittest.main()
