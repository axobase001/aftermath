from __future__ import annotations

from xml.etree import ElementTree as ET

from .nodes import Node

MML_NS = "http://www.w3.org/1998/Math/MathML"

ET.register_namespace("", MML_NS)


def mtag(name: str) -> str:
    return f"{{{MML_NS}}}{name}"


def render_mathml(ir: Node) -> str:
    math = ET.Element(mtag("math"))
    math.append(render_node(ir))
    return ET.tostring(math, encoding="unicode")


def render_node(ir: Node) -> ET.Element:
    kind = ir.get("kind")
    attrs = ir.get("attrs", {})
    if kind == "empty":
        return ET.Element(mtag("mrow"))
    if kind == "row":
        elem = ET.Element(mtag("mrow"))
        for child in ir.get("children", []):
            elem.append(render_node(child))
        return elem
    if kind == "identifier":
        return text_elem("mi", ir.get("value", ""))
    if kind == "number":
        return text_elem("mn", ir.get("value", ""))
    if kind == "operator":
        return text_elem("mo", ir.get("value", ""))
    if kind == "function":
        return text_elem("mi", ir.get("value", ""))
    if kind == "fraction":
        elem = ET.Element(mtag("mfrac"))
        children = ir.get("children", [])
        elem.append(render_node(children[0]) if len(children) > 0 else ET.Element(mtag("mrow")))
        elem.append(render_node(children[1]) if len(children) > 1 else ET.Element(mtag("mrow")))
        return elem
    if kind == "superscript":
        elem = ET.Element(mtag("msup"))
        elem.append(render_node(attrs.get("base", {"kind": "empty"})))
        elem.append(render_node(attrs.get("sup", {"kind": "empty"})))
        return elem
    if kind == "subscript":
        elem = ET.Element(mtag("msub"))
        elem.append(render_node(attrs.get("base", {"kind": "empty"})))
        elem.append(render_node(attrs.get("sub", {"kind": "empty"})))
        return elem
    if kind == "subsup":
        elem = ET.Element(mtag("msubsup"))
        elem.append(render_node(attrs.get("base", {"kind": "empty"})))
        elem.append(render_node(attrs.get("sub", {"kind": "empty"})))
        elem.append(render_node(attrs.get("sup", {"kind": "empty"})))
        return elem
    if kind == "sqrt":
        elem = ET.Element(mtag("msqrt"))
        elem.append(render_node(attrs.get("body", {"kind": "empty"})))
        return elem
    if kind == "root":
        elem = ET.Element(mtag("mroot"))
        elem.append(render_node(attrs.get("body", {"kind": "empty"})))
        elem.append(render_node(attrs.get("degree", {"kind": "empty"})))
        return elem
    if kind == "nary":
        return render_nary(ir)
    if kind == "fence":
        elem = ET.Element(mtag("mrow"))
        elem.append(text_elem("mo", attrs.get("open", "(")))
        elem.append(render_node(attrs.get("body", {"kind": "empty"})))
        elem.append(text_elem("mo", attrs.get("close", ")")))
        return elem
    if kind == "accent":
        elem = ET.Element(mtag("mover"))
        elem.append(render_node(attrs.get("body", {"kind": "empty"})))
        elem.append(text_elem("mo", accent_symbol(attrs.get("accent", "hat"))))
        return elem
    if kind == "matrix":
        table = ET.Element(mtag("mtable"))
        for row in attrs.get("rows", []):
            mtr = ET.SubElement(table, mtag("mtr"))
            for cell in row:
                mtd = ET.SubElement(mtr, mtag("mtd"))
                mtd.append(render_node(cell))
        return table
    if kind == "function_apply":
        elem = ET.Element(mtag("mrow"))
        elem.append(render_node(attrs.get("name", {"kind": "empty"})))
        elem.append(render_node(attrs.get("body", {"kind": "empty"})))
        return elem
    elem = ET.Element(mtag("mrow"))
    for child in ir.get("children", []):
        elem.append(render_node(child))
    return elem


def render_nary(ir: Node) -> ET.Element:
    attrs = ir.get("attrs", {})
    op = attrs.get("op", "")
    base = text_elem("mo", op)
    sub = attrs.get("sub", {"kind": "empty"})
    sup = attrs.get("sup", {"kind": "empty"})
    body = attrs.get("body", {"kind": "empty"})
    has_sub = sub.get("kind") != "empty"
    has_sup = sup.get("kind") != "empty"
    row = ET.Element(mtag("mrow"))
    if has_sub and has_sup:
        scripted = ET.SubElement(row, mtag("munderover"))
        scripted.append(base)
        scripted.append(render_node(sub))
        scripted.append(render_node(sup))
    elif has_sub:
        scripted = ET.SubElement(row, mtag("munder"))
        scripted.append(base)
        scripted.append(render_node(sub))
    elif has_sup:
        scripted = ET.SubElement(row, mtag("mover"))
        scripted.append(base)
        scripted.append(render_node(sup))
    else:
        row.append(base)
    row.append(render_node(body))
    return row


def text_elem(name: str, value: str) -> ET.Element:
    elem = ET.Element(mtag(name))
    elem.text = value
    return elem


def accent_symbol(name: str) -> str:
    return {
        "hat": "^",
        "bar": "\u00af",
        "tilde": "~",
        "dot": ".",
    }.get(name, name)
