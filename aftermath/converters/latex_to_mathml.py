from __future__ import annotations

from xml.etree import ElementTree as ET

from .latex_to_omml import LatexParser, Node

MATHML_NS = "http://www.w3.org/1998/Math/MathML"
ET.register_namespace("", MATHML_NS)


def tag(name: str) -> str:
    return f"{{{MATHML_NS}}}{name}"


def latex_to_mathml(latex: str) -> str:
    """Convert supported LaTeX to a small presentation MathML subset.

    The DOCX patch path uses OMML directly today. This function exists for the
    public CLI contract and for future replacement by a stronger MathML backend.
    """
    root = ET.Element(tag("math"))
    root.append(node_to_mathml(LatexParser(latex).parse()))
    return ET.tostring(root, encoding="unicode")


def node_to_mathml(node: Node) -> ET.Element:
    if node.kind == "seq":
        row = ET.Element(tag("mrow"))
        for child in node.children:
            row.append(node_to_mathml(child))
        return row
    if node.kind == "text":
        mi = ET.Element(tag("mi"))
        mi.text = node.value or ""
        return mi
    if node.kind == "frac":
        el = ET.Element(tag("mfrac"))
        el.append(node_to_mathml(node.children[0]))
        el.append(node_to_mathml(node.children[1]))
        return el
    if node.kind == "sqrt":
        el = ET.Element(tag("msqrt"))
        el.append(node_to_mathml(node.children[0]))
        return el
    if node.kind == "supsub":
        extra = node.extra or {}
        name = "msubsup" if "sup" in extra and "sub" in extra else "msup" if "sup" in extra else "msub"
        el = ET.Element(tag(name))
        el.append(node_to_mathml(node.children[0]))
        if "sub" in extra:
            el.append(node_to_mathml(extra["sub"]))
        if "sup" in extra:
            el.append(node_to_mathml(extra["sup"]))
        return el
    mi = ET.Element(tag("mi"))
    mi.text = node.value or node.kind
    return mi
