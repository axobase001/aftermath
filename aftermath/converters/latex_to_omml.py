from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass

from aftermath.errors import ConversionError

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

ET.register_namespace("m", M_NS)
ET.register_namespace("w", W_NS)


GREEK = {
    "alpha": "α",
    "beta": "β",
    "gamma": "γ",
    "delta": "δ",
    "epsilon": "ε",
    "theta": "θ",
    "lambda": "λ",
    "mu": "μ",
    "pi": "π",
    "rho": "ρ",
    "sigma": "σ",
    "tau": "τ",
    "phi": "φ",
    "omega": "ω",
    "Gamma": "Γ",
    "Delta": "Δ",
    "Theta": "Θ",
    "Lambda": "Λ",
    "Pi": "Π",
    "Sigma": "Σ",
    "Phi": "Φ",
    "Omega": "Ω",
}

SYMBOLS = {
    "in": "∈",
    "notin": "∉",
    "times": "×",
    "cdot": "·",
    "pm": "±",
    "le": "≤",
    "leq": "≤",
    "ge": "≥",
    "geq": "≥",
    "neq": "≠",
    "approx": "≈",
    "to": "→",
    "rightarrow": "→",
    "leftarrow": "←",
    "infty": "∞",
    "partial": "∂",
    "nabla": "∇",
}

BLACKBOARD = {
    "R": "ℝ",
    "N": "ℕ",
    "Z": "ℤ",
    "Q": "ℚ",
    "C": "ℂ",
}


def mtag(name: str) -> str:
    return f"{{{M_NS}}}{name}"


def wtag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


@dataclass
class Node:
    kind: str
    value: str | None = None
    children: tuple["Node", ...] = ()
    extra: dict | None = None


TEXT_KINDS = {"text"}


def text_node(value: str) -> Node:
    return Node("text", value=value)


def seq_node(children: list[Node]) -> Node:
    flat: list[Node] = []
    for child in children:
        if child.kind == "seq":
            flat.extend(child.children)
        elif child.kind == "text" and child.value == "":
            continue
        else:
            flat.append(child)
    if len(flat) == 1:
        return flat[0]
    return Node("seq", children=tuple(flat))


class LatexParser:
    def __init__(self, source: str):
        self.source = source.strip()
        self.i = 0

    def parse(self) -> Node:
        if not self.source:
            raise ConversionError("empty formula")
        node = self.parse_until(stop_chars="")
        self.skip_spaces()
        if self.i != len(self.source):
            raise ConversionError(f"unexpected input at position {self.i}")
        return node

    def parse_until(self, stop_chars: str) -> Node:
        children: list[Node] = []
        text: list[str] = []
        while self.i < len(self.source):
            ch = self.source[self.i]
            if ch in stop_chars:
                break
            if ch == "}":
                break
            if ch == "\\":
                self.flush_text(children, text)
                children.append(self.parse_command())
                continue
            if ch in "^_":
                self.flush_text(children, text)
                if not children:
                    raise ConversionError(f"script without base at position {self.i}")
                marker = ch
                self.i += 1
                script = self.parse_atom()
                base = children.pop()
                children.append(self.attach_script(base, marker, script))
                continue
            if ch == "{":
                self.flush_text(children, text)
                children.append(self.parse_group())
                continue
            if ch == "&":
                text.append(" ")
                self.i += 1
                continue
            text.append(ch)
            self.i += 1
        self.flush_text(children, text)
        return seq_node(children)

    def parse_atom(self) -> Node:
        self.skip_spaces()
        if self.i >= len(self.source):
            raise ConversionError("missing script argument")
        ch = self.source[self.i]
        if ch == "{":
            return self.parse_group()
        if ch == "\\":
            return self.parse_command()
        self.i += 1
        return text_node(ch)

    def parse_group(self) -> Node:
        if self.source[self.i] != "{":
            raise ConversionError(f"expected group at position {self.i}")
        self.i += 1
        node = self.parse_until(stop_chars="")
        if self.i >= len(self.source) or self.source[self.i] != "}":
            raise ConversionError("unclosed group")
        self.i += 1
        return node

    def parse_command(self) -> Node:
        if self.source[self.i] != "\\":
            raise ConversionError("internal parser error")
        self.i += 1
        if self.i >= len(self.source):
            return text_node("\\")
        if self.source[self.i] in "\\{}[](),;:":
            ch = self.source[self.i]
            self.i += 1
            if ch in ",;:":
                return text_node(" ")
            return text_node(ch)

        start = self.i
        while self.i < len(self.source) and self.source[self.i].isalpha():
            self.i += 1
        name = self.source[start:self.i]
        if not name:
            ch = self.source[self.i]
            self.i += 1
            return text_node(ch)

        if name in {"left", "right"}:
            self.skip_spaces()
            if self.i < len(self.source):
                delimiter = self.source[self.i]
                self.i += 1
                if delimiter == ".":
                    return text_node("")
                return text_node(delimiter)
            return text_node("")

        if name == "frac":
            return Node("frac", children=(self.parse_required_group(name), self.parse_required_group(name)))
        if name == "sqrt":
            return Node("sqrt", children=(self.parse_required_group(name),))
        if name in {"hat", "bar", "tilde"}:
            return Node("accent", value=name, children=(self.parse_required_group(name),))
        if name == "mathbb":
            group = latex_plain_text(self.parse_required_group(name))
            return text_node("".join(BLACKBOARD.get(c, c) for c in group))
        if name in {"sum", "int"}:
            symbol = "∑" if name == "sum" else "∫"
            return Node("nary", value=symbol)
        if name == "begin":
            env = latex_plain_text(self.parse_required_group(name))
            return self.parse_environment(env)
        if name in GREEK:
            return text_node(GREEK[name])
        if name in SYMBOLS:
            return text_node(SYMBOLS[name])

        raise ConversionError(f"unsupported LaTeX command: \\{name}")

    def parse_environment(self, env: str) -> Node:
        end = f"\\end{{{env}}}"
        end_index = self.source.find(end, self.i)
        if end_index < 0:
            raise ConversionError(f"unclosed environment: {env}")
        raw = self.source[self.i:end_index]
        self.i = end_index + len(end)

        if env in {"matrix", "pmatrix", "bmatrix", "cases", "aligned", "align"}:
            rows = split_rows(raw)
            parsed_rows: list[list[Node]] = []
            for row in rows:
                cells = [cell.strip() for cell in row.split("&")]
                parsed_rows.append([LatexParser(cell).parse() if cell else text_node("") for cell in cells])
            if env == "cases":
                return Node("delimited_matrix", value="{", children=(Node("matrix", children=tuple(Node("row", children=tuple(r)) for r in parsed_rows)),), extra={"end": ""})
            if env == "pmatrix":
                return Node("delimited_matrix", value="(", children=(Node("matrix", children=tuple(Node("row", children=tuple(r)) for r in parsed_rows)),), extra={"end": ")"})
            if env == "bmatrix":
                return Node("delimited_matrix", value="[", children=(Node("matrix", children=tuple(Node("row", children=tuple(r)) for r in parsed_rows)),), extra={"end": "]"})
            return Node("matrix", children=tuple(Node("row", children=tuple(r)) for r in parsed_rows))

        raise ConversionError(f"unsupported LaTeX environment: {env}")

    def parse_required_group(self, command_name: str) -> Node:
        self.skip_spaces()
        if self.i >= len(self.source) or self.source[self.i] != "{":
            raise ConversionError(f"\\{command_name} requires a braced argument")
        return self.parse_group()

    def attach_script(self, base: Node, marker: str, script: Node) -> Node:
        if base.kind == "supsub":
            extra = dict(base.extra or {})
            if marker == "^":
                extra["sup"] = script
            else:
                extra["sub"] = script
            return Node("supsub", children=base.children, extra=extra)
        if marker == "^":
            return Node("supsub", children=(base,), extra={"sup": script})
        return Node("supsub", children=(base,), extra={"sub": script})

    def skip_spaces(self) -> None:
        while self.i < len(self.source) and self.source[self.i].isspace():
            self.i += 1

    @staticmethod
    def flush_text(children: list[Node], text: list[str]) -> None:
        if text:
            children.append(text_node("".join(text)))
            text.clear()


def split_rows(raw: str) -> list[str]:
    normalized = raw.replace("\r\n", "\n").replace("\r", "\n")
    normalized = re.sub(r"\\\\", "\n", normalized)
    return [row.strip() for row in normalized.split("\n") if row.strip()]


def latex_plain_text(node: Node) -> str:
    if node.kind == "text":
        return node.value or ""
    if node.kind == "seq":
        return "".join(latex_plain_text(child) for child in node.children)
    raise ConversionError("expected plain text")


def latex_to_omml(latex: str) -> ET.Element:
    node = LatexParser(latex).parse()
    omath = ET.Element(mtag("oMath"))
    append_node(omath, node)
    return omath


def append_node(parent: ET.Element, node: Node) -> None:
    if node.kind == "seq":
        for child in node.children:
            append_node(parent, child)
        return
    if node.kind == "text":
        append_text(parent, node.value or "")
        return
    if node.kind == "frac":
        frac = ET.SubElement(parent, mtag("f"))
        num = ET.SubElement(frac, mtag("num"))
        append_node(num, node.children[0])
        den = ET.SubElement(frac, mtag("den"))
        append_node(den, node.children[1])
        return
    if node.kind == "sqrt":
        rad = ET.SubElement(parent, mtag("rad"))
        ET.SubElement(rad, mtag("deg"))
        elem = ET.SubElement(rad, mtag("e"))
        append_node(elem, node.children[0])
        return
    if node.kind == "accent":
        acc = ET.SubElement(parent, mtag("acc"))
        acc_pr = ET.SubElement(acc, mtag("accPr"))
        chr_el = ET.SubElement(acc_pr, mtag("chr"))
        chr_el.set(mtag("val"), {"hat": "̂", "bar": "̅", "tilde": "̃"}[node.value or "hat"])
        elem = ET.SubElement(acc, mtag("e"))
        append_node(elem, node.children[0])
        return
    if node.kind == "supsub":
        extra = node.extra or {}
        base = node.children[0]
        if "sup" in extra and "sub" in extra:
            el = ET.SubElement(parent, mtag("sSubSup"))
            elem = ET.SubElement(el, mtag("e"))
            append_node(elem, base)
            sub = ET.SubElement(el, mtag("sub"))
            append_node(sub, extra["sub"])
            sup = ET.SubElement(el, mtag("sup"))
            append_node(sup, extra["sup"])
        elif "sup" in extra:
            el = ET.SubElement(parent, mtag("sSup"))
            elem = ET.SubElement(el, mtag("e"))
            append_node(elem, base)
            sup = ET.SubElement(el, mtag("sup"))
            append_node(sup, extra["sup"])
        else:
            el = ET.SubElement(parent, mtag("sSub"))
            elem = ET.SubElement(el, mtag("e"))
            append_node(elem, base)
            sub = ET.SubElement(el, mtag("sub"))
            append_node(sub, extra["sub"])
        return
    if node.kind == "nary":
        nary = ET.SubElement(parent, mtag("nary"))
        nary_pr = ET.SubElement(nary, mtag("naryPr"))
        chr_el = ET.SubElement(nary_pr, mtag("chr"))
        chr_el.set(mtag("val"), node.value or "∑")
        ET.SubElement(nary, mtag("sub"))
        ET.SubElement(nary, mtag("sup"))
        ET.SubElement(nary, mtag("e"))
        return
    if node.kind == "matrix":
        matrix = ET.SubElement(parent, mtag("m"))
        for row in node.children:
            mr = ET.SubElement(matrix, mtag("mr"))
            for cell in row.children:
                e = ET.SubElement(mr, mtag("e"))
                append_node(e, cell)
        return
    if node.kind == "delimited_matrix":
        d = ET.SubElement(parent, mtag("d"))
        d_pr = ET.SubElement(d, mtag("dPr"))
        beg = ET.SubElement(d_pr, mtag("begChr"))
        beg.set(mtag("val"), node.value or "(")
        end = ET.SubElement(d_pr, mtag("endChr"))
        end.set(mtag("val"), (node.extra or {}).get("end", ")"))
        elem = ET.SubElement(d, mtag("e"))
        append_node(elem, node.children[0])
        return
    raise ConversionError(f"unsupported parsed node: {node.kind}")


def append_text(parent: ET.Element, value: str) -> None:
    if not value:
        return
    run = ET.SubElement(parent, mtag("r"))
    text = ET.SubElement(run, mtag("t"))
    text.text = normalize_math_text(value)


def normalize_math_text(value: str) -> str:
    replacements = {
        r"\ ": " ",
        "~": " ",
    }
    for src, dst in replacements.items():
        value = value.replace(src, dst)
    return re.sub(r"\s+", " ", value)


def omml_to_paragraph(omath: ET.Element, paragraph_properties: ET.Element | None = None) -> ET.Element:
    p = ET.Element(wtag("p"))
    if paragraph_properties is not None:
        p.append(clone_element(paragraph_properties))
    para = ET.SubElement(p, mtag("oMathPara"))
    para.append(omath)
    return p


def clone_element(element: ET.Element) -> ET.Element:
    return ET.fromstring(ET.tostring(element, encoding="utf-8"))
