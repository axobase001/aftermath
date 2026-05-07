from __future__ import annotations

from .nodes import Node

GREEK_LATEX = {
    "\u03b1": r"\alpha",
    "\u03b2": r"\beta",
    "\u03b3": r"\gamma",
    "\u03b4": r"\delta",
    "\u03b5": r"\epsilon",
    "\u03b8": r"\theta",
    "\u03bb": r"\lambda",
    "\u03bc": r"\mu",
    "\u03c0": r"\pi",
    "\u03c1": r"\rho",
    "\u03c3": r"\sigma",
    "\u03c4": r"\tau",
    "\u03c6": r"\phi",
    "\u03c9": r"\omega",
    "\u0393": r"\Gamma",
    "\u0394": r"\Delta",
    "\u0398": r"\Theta",
    "\u039b": r"\Lambda",
    "\u03a0": r"\Pi",
    "\u03a3": r"\Sigma",
    "\u03a6": r"\Phi",
    "\u03a9": r"\Omega",
}

OP_LATEX = {
    "\u00d7": r"\times",
    "\u2260": r"\neq",
    "\u2264": r"\leq",
    "\u2265": r"\geq",
    "\u2192": r"\to",
    "\u2190": r"\leftarrow",
    "\u2208": r"\in",
    "\u2211": r"\sum",
    "\u222b": r"\int",
    "\u220f": r"\prod",
}

NARY_LATEX = {
    "sum": r"\sum",
    "integral": r"\int",
    "product": r"\prod",
    "limit": r"\lim",
}


def render_latex(ir: Node) -> str:
    return render_node(ir).strip()


def render_node(ir: Node) -> str:
    kind = ir.get("kind")
    attrs = ir.get("attrs", {})
    if kind == "empty":
        return ""
    if kind == "row":
        return join_row([render_node(child) for child in ir.get("children", [])])
    if kind == "identifier":
        return render_identifier(ir.get("value", ""))
    if kind == "number":
        return ir.get("value", "")
    if kind == "operator":
        return OP_LATEX.get(ir.get("value", ""), ir.get("value", ""))
    if kind == "function":
        return "\\" + ir.get("value", "")
    if kind == "fraction":
        children = ir.get("children", [])
        num = render_node(children[0]) if len(children) > 0 else ""
        den = render_node(children[1]) if len(children) > 1 else ""
        return rf"\frac{{{num}}}{{{den}}}"
    if kind == "superscript":
        return f"{group_if_needed(attrs.get('base'))}^{{{render_node(attrs.get('sup', {'kind': 'empty'}))}}}"
    if kind == "subscript":
        return f"{group_if_needed(attrs.get('base'))}_{{{render_node(attrs.get('sub', {'kind': 'empty'}))}}}"
    if kind == "subsup":
        base = group_if_needed(attrs.get("base"))
        sub = render_node(attrs.get("sub", {"kind": "empty"}))
        sup = render_node(attrs.get("sup", {"kind": "empty"}))
        return f"{base}_{{{sub}}}^{{{sup}}}"
    if kind == "sqrt":
        return rf"\sqrt{{{render_node(attrs.get('body', {'kind': 'empty'}))}}}"
    if kind == "root":
        degree = render_node(attrs.get("degree", {"kind": "empty"}))
        body = render_node(attrs.get("body", {"kind": "empty"}))
        return rf"\sqrt[{degree}]{{{body}}}"
    if kind == "nary":
        return render_nary(ir)
    if kind == "fence":
        open_chr = attrs.get("open", "(")
        close_chr = attrs.get("close", ")")
        body = attrs.get("body", {"kind": "empty"})
        if open_chr == "{" and body.get("kind") == "matrix":
            return render_matrix(body, env="cases")
        return rf"\left{open_chr}{render_node(body)}\right{close_chr}"
    if kind == "accent":
        command = {"hat": "hat", "bar": "bar", "tilde": "tilde", "dot": "dot"}.get(attrs.get("accent"), "hat")
        return rf"\{command}{{{render_node(attrs.get('body', {'kind': 'empty'}))}}}"
    if kind == "matrix":
        return render_matrix(ir)
    if kind == "function_apply":
        return join_row([
            render_node(attrs.get("name", {"kind": "empty"})),
            render_node(attrs.get("body", {"kind": "empty"})),
        ])
    return join_row([render_node(child) for child in ir.get("children", [])])


def render_identifier(value: str) -> str:
    return GREEK_LATEX.get(value, value)


def render_nary(ir: Node) -> str:
    attrs = ir.get("attrs", {})
    command = NARY_LATEX.get(attrs.get("op_name"), OP_LATEX.get(attrs.get("op", ""), attrs.get("op", "")))
    sub = render_node(attrs.get("sub", {"kind": "empty"}))
    sup = render_node(attrs.get("sup", {"kind": "empty"}))
    body = render_node(attrs.get("body", {"kind": "empty"}))
    scripts = ""
    if sub:
        scripts += f"_{{{sub}}}"
    if sup:
        scripts += f"^{{{sup}}}"
    return join_row([command + scripts, body])


def render_matrix(ir: Node, env: str = "bmatrix") -> str:
    rows = []
    for row_items in ir.get("attrs", {}).get("rows", []):
        rows.append(" & ".join(render_node(cell) for cell in row_items))
    return rf"\begin{{{env}}}" + r" \\ ".join(rows) + rf"\end{{{env}}}"


def group_if_needed(ir: Node | None) -> str:
    if not ir:
        return ""
    rendered = render_node(ir)
    if ir.get("kind") in {"row", "fraction", "sqrt", "root", "nary"}:
        return "{" + rendered + "}"
    return rendered


def join_row(parts: list[str]) -> str:
    out = ""
    for part in [item for item in parts if item]:
        if not out:
            out = part
            continue
        if needs_space(out[-1], part[0]):
            out += " "
        out += part
    return out


def needs_space(left: str, right: str) -> bool:
    if left.isalnum() and right.isalnum():
        return True
    if left in ")]}" or right in "([{_^":
        return False
    if right in "+-=*/,.;:)]}":
        return True
    if left in "+-=*/([{":
        return True
    return False
