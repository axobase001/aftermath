from __future__ import annotations

import json
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

from aftermath.docx.reader import M_NS, NS, local_name
from .canonicalize import canonical_hash
from .nodes import Node, node, row
from .render_latex import render_latex
from .render_mathml import render_mathml


CONTROL_NODES = {
    "ctrlPr",
    "rPr",
    "argPr",
    "fPr",
    "radPr",
    "dPr",
    "accPr",
    "naryPr",
    "mPr",
    "sSubPr",
    "sSupPr",
    "sSubSupPr",
    "proofErr",
}

ACCENT_CHARS = {
    "\u0302": "hat",
    "\u0304": "bar",
    "\u0303": "tilde",
    "\u0307": "dot",
    "^": "hat",
    "\u00af": "bar",
    "~": "tilde",
    ".": "dot",
}

NARY_NAMES = {
    "\u2211": "sum",
    "\u222b": "integral",
    "\u220f": "product",
    "lim": "limit",
}

OPERATORS = set("+-=*/()[]{}<>|,.;:")
UNICODE_OPERATORS = {"=", "\u2260", "\u2264", "\u2265", "\u00d7", "\u00b1", "\u2212", "\u2192", "\u2190", "\u2208"}
FUNCTION_NAMES = {"sin", "cos", "tan", "arctan", "log", "ln", "exp", "max", "min", "argmax", "argmin", "ReLU"}


@dataclass
class ReadContext:
    unsupported: list[str] = field(default_factory=list)

    def add_unsupported(self, elem: ET.Element) -> None:
        name = local_name(elem.tag)
        if name not in self.unsupported:
            self.unsupported.append(name)


def omml_xml_to_ir_record(raw_omml_xml: str) -> dict:
    try:
        elem = ET.fromstring(raw_omml_xml)
    except ET.ParseError as exc:
        return {
            "reconstruction_status": "failed",
            "equation_ir": None,
            "normalized_latex": None,
            "mathml": None,
            "canonical_hash": None,
            "unsupported_features": ["parse_error"],
            "error_message": str(exc),
        }
    return omml_to_ir_record(elem)


def omml_to_ir_record(omml: ET.Element) -> dict:
    ctx = ReadContext()
    ir = omml_to_ir(omml, ctx)
    status = "ok" if not ctx.unsupported else "partial"
    try:
        mathml = render_mathml(ir)
        latex = render_latex(ir)
        ir_hash = canonical_hash(ir)
        error = None
    except Exception as exc:  # pragma: no cover - defensive report path
        status = "failed"
        mathml = None
        latex = None
        ir_hash = None
        error = str(exc)
    return {
        "reconstruction_status": status,
        "equation_ir": ir,
        "normalized_latex": latex,
        "mathml": mathml,
        "canonical_hash": ir_hash,
        "unsupported_features": ctx.unsupported,
        "error_message": error,
    }


def omml_to_ir(elem: ET.Element, ctx: ReadContext | None = None) -> Node:
    ctx = ctx or ReadContext()
    return read_element(elem, ctx)


def read_element(elem: ET.Element | None, ctx: ReadContext) -> Node:
    if elem is None:
        return node("empty")
    name = local_name(elem.tag)
    if name in {"oMath", "oMathPara", "e", "num", "den", "sup", "sub", "deg", "fName"}:
        return read_row(elem, ctx)
    if name == "r":
        return read_text_run(elem)
    if name == "f":
        return node("fraction", [read_child(elem, "num", ctx), read_child(elem, "den", ctx)])
    if name == "sSup":
        return node("superscript", base=read_child(elem, "e", ctx), sup=read_child(elem, "sup", ctx))
    if name == "sSub":
        return node("subscript", base=read_child(elem, "e", ctx), sub=read_child(elem, "sub", ctx))
    if name == "sSubSup":
        return node(
            "subsup",
            base=read_child(elem, "e", ctx),
            sub=read_child(elem, "sub", ctx),
            sup=read_child(elem, "sup", ctx),
        )
    if name == "rad":
        degree = elem.find("m:deg", NS)
        body = read_child(elem, "e", ctx)
        if degree is None or not meaningful_children(degree):
            return node("sqrt", body=body)
        return node("root", body=body, degree=read_element(degree, ctx))
    if name == "nary":
        return read_nary(elem, ctx)
    if name == "d":
        return read_delimiter(elem, ctx)
    if name == "acc":
        return read_accent(elem, ctx)
    if name == "m":
        return read_matrix(elem, ctx)
    if name in {"eqArr", "bar"}:
        return read_row(elem, ctx)
    if name == "func":
        return read_function(elem, ctx)
    if name in CONTROL_NODES:
        return node("empty")
    ctx.add_unsupported(elem)
    return read_row(elem, ctx)


def read_row(elem: ET.Element, ctx: ReadContext) -> Node:
    return row([read_element(child, ctx) for child in meaningful_children(elem)])


def read_text_run(elem: ET.Element) -> Node:
    text = "".join(t.text or "" for t in elem.findall(".//m:t", NS))
    return row([token_node(token) for token in split_tokens(text)])


def token_node(token: str) -> Node:
    if token == "":
        return node("empty")
    if token.isdigit() or is_decimal(token):
        return node("number", value=token)
    if token in OPERATORS or token in UNICODE_OPERATORS or token.startswith("\\"):
        return node("operator", value=token)
    if token in FUNCTION_NAMES:
        return node("function", value=token)
    return node("identifier", value=token)


def read_child(elem: ET.Element, child_name: str, ctx: ReadContext) -> Node:
    return read_element(elem.find(f"m:{child_name}", NS), ctx)


def read_nary(elem: ET.Element, ctx: ReadContext) -> Node:
    chr_elem = elem.find("m:naryPr/m:chr", NS)
    op = chr_elem.attrib.get(f"{{{M_NS}}}val") if chr_elem is not None else None
    op = op or "\u2211"
    return node(
        "nary",
        op=op,
        op_name=NARY_NAMES.get(op, op),
        sub=read_child(elem, "sub", ctx),
        sup=read_child(elem, "sup", ctx),
        body=read_child(elem, "e", ctx),
    )


def read_delimiter(elem: ET.Element, ctx: ReadContext) -> Node:
    beg = elem.find("m:dPr/m:begChr", NS)
    end = elem.find("m:dPr/m:endChr", NS)
    open_chr = beg.attrib.get(f"{{{M_NS}}}val") if beg is not None else "("
    close_chr = end.attrib.get(f"{{{M_NS}}}val") if end is not None else ")"
    return node("fence", open=open_chr, close=close_chr, body=read_child(elem, "e", ctx))


def read_accent(elem: ET.Element, ctx: ReadContext) -> Node:
    chr_elem = elem.find("m:accPr/m:chr", NS)
    raw = chr_elem.attrib.get(f"{{{M_NS}}}val") if chr_elem is not None else "^"
    return node("accent", accent=ACCENT_CHARS.get(raw, raw), body=read_child(elem, "e", ctx))


def read_matrix(elem: ET.Element, ctx: ReadContext) -> Node:
    rows = []
    for mr in elem.findall("m:mr", NS):
        rows.append([read_element(cell, ctx) for cell in mr.findall("m:e", NS)])
    return node("matrix", rows=rows)


def read_function(elem: ET.Element, ctx: ReadContext) -> Node:
    name = read_child(elem, "fName", ctx)
    body = read_child(elem, "e", ctx)
    return node("function_apply", name=name, body=body)


def meaningful_children(elem: ET.Element | None) -> list[ET.Element]:
    if elem is None:
        return []
    return [child for child in list(elem) if local_name(child.tag) not in CONTROL_NODES]


def split_tokens(text: str) -> list[str]:
    tokens: list[str] = []
    current = ""
    current_kind = None
    for char in text:
        if char.isspace():
            if current:
                tokens.append(current)
                current = ""
            current_kind = None
            continue
        kind = "word" if char.isalnum() or char == "_" else "operator"
        if current and current_kind == kind == "word":
            current += char
        else:
            if current:
                tokens.append(current)
            current = char
            current_kind = kind
    if current:
        tokens.append(current)
    return tokens


def is_decimal(token: str) -> bool:
    try:
        float(token)
    except ValueError:
        return False
    return any(char.isdigit() for char in token)


def ir_record_to_json(record: dict) -> str:
    return json.dumps(record, ensure_ascii=False, indent=2)
