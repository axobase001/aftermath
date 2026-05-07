from __future__ import annotations

from xml.etree import ElementTree as ET

from aftermath.docx.reader import M_NS

MML_NS = "http://www.w3.org/1998/Math/MathML"
NS = {"m": M_NS}

ET.register_namespace("", MML_NS)


def omml_to_mathml(omml: ET.Element) -> str:
    math = ET.Element(f"{{{MML_NS}}}math")
    for child in meaningful_children(omml):
        converted = convert_element(child)
        if converted is not None:
            math.append(converted)
    return ET.tostring(math, encoding="unicode")


def convert_element(elem: ET.Element) -> ET.Element | None:
    name = local_name(elem.tag)
    if name in {"oMath", "oMathPara", "e", "num", "den", "sup", "sub", "deg"}:
        row = ET.Element(f"{{{MML_NS}}}mrow")
        for child in meaningful_children(elem):
            converted = convert_element(child)
            if converted is not None:
                row.append(converted)
        return unwrap_single(row)

    if name == "r":
        return text_token("".join(t.text or "" for t in elem.findall(".//m:t", NS)))

    if name == "f":
        frac = ET.Element(f"{{{MML_NS}}}mfrac")
        num = elem.find("m:num", NS)
        den = elem.find("m:den", NS)
        frac.append(convert_element(num) if num is not None else empty_row())
        frac.append(convert_element(den) if den is not None else empty_row())
        return frac

    if name == "sSup":
        sup = ET.Element(f"{{{MML_NS}}}msup")
        base = elem.find("m:e", NS)
        exponent = elem.find("m:sup", NS)
        sup.append(convert_element(base) if base is not None else empty_row())
        sup.append(convert_element(exponent) if exponent is not None else empty_row())
        return sup

    if name == "sSub":
        sub = ET.Element(f"{{{MML_NS}}}msub")
        base = elem.find("m:e", NS)
        index = elem.find("m:sub", NS)
        sub.append(convert_element(base) if base is not None else empty_row())
        sub.append(convert_element(index) if index is not None else empty_row())
        return sub

    if name == "sSubSup":
        sub_sup = ET.Element(f"{{{MML_NS}}}msubsup")
        base = elem.find("m:e", NS)
        index = elem.find("m:sub", NS)
        exponent = elem.find("m:sup", NS)
        sub_sup.append(convert_element(base) if base is not None else empty_row())
        sub_sup.append(convert_element(index) if index is not None else empty_row())
        sub_sup.append(convert_element(exponent) if exponent is not None else empty_row())
        return sub_sup

    if name == "rad":
        degree = elem.find("m:deg", NS)
        body = elem.find("m:e", NS)
        if degree is None or not list(meaningful_children(degree)):
            rad = ET.Element(f"{{{MML_NS}}}msqrt")
            rad.append(convert_element(body) if body is not None else empty_row())
            return rad
        root = ET.Element(f"{{{MML_NS}}}mroot")
        root.append(convert_element(body) if body is not None else empty_row())
        root.append(convert_element(degree))
        return root

    if name == "m":
        table = ET.Element(f"{{{MML_NS}}}mtable")
        for row in elem.findall("m:mr", NS):
            mtr = ET.SubElement(table, f"{{{MML_NS}}}mtr")
            for cell in row.findall("m:e", NS):
                mtd = ET.SubElement(mtr, f"{{{MML_NS}}}mtd")
                converted = convert_element(cell)
                mtd.append(converted if converted is not None else empty_row())
        return table

    if name == "d":
        fenced = ET.Element(f"{{{MML_NS}}}mrow")
        fenced.append(operator_token("("))
        body = elem.find("m:e", NS)
        fenced.append(convert_element(body) if body is not None else empty_row())
        fenced.append(operator_token(")"))
        return fenced

    if name == "acc":
        mover = ET.Element(f"{{{MML_NS}}}mover")
        body = elem.find("m:e", NS)
        mover.append(convert_element(body) if body is not None else empty_row())
        mover.append(operator_token("^"))
        return mover

    row = ET.Element(f"{{{MML_NS}}}mrow")
    for child in meaningful_children(elem):
        converted = convert_element(child)
        if converted is not None:
            row.append(converted)
    return unwrap_single(row)


def meaningful_children(elem: ET.Element | None) -> list[ET.Element]:
    if elem is None:
        return []
    return [child for child in list(elem) if local_name(child.tag) not in {"ctrlPr", "rPr", "argPr", "fPr", "radPr", "dPr", "accPr"}]


def text_token(text: str) -> ET.Element:
    row = ET.Element(f"{{{MML_NS}}}mrow")
    for token in split_tokens(text):
        if token.strip() == "":
            continue
        if token.isdigit():
            elem = ET.SubElement(row, f"{{{MML_NS}}}mn")
        elif token in "+-=*/()[]{}<>≤≥≠→←∈∑∫":
            elem = ET.SubElement(row, f"{{{MML_NS}}}mo")
        else:
            elem = ET.SubElement(row, f"{{{MML_NS}}}mi")
        elem.text = token
    return unwrap_single(row)


def split_tokens(text: str) -> list[str]:
    tokens: list[str] = []
    current = ""
    mode = None
    for char in text:
        char_mode = "alnum" if char.isalnum() else "other"
        if char.isspace():
            if current:
                tokens.append(current)
                current = ""
            mode = None
            continue
        if mode == char_mode and char_mode == "alnum":
            current += char
        else:
            if current:
                tokens.append(current)
            current = char
            mode = char_mode
    if current:
        tokens.append(current)
    return tokens


def operator_token(text: str) -> ET.Element:
    elem = ET.Element(f"{{{MML_NS}}}mo")
    elem.text = text
    return elem


def empty_row() -> ET.Element:
    return ET.Element(f"{{{MML_NS}}}mrow")


def unwrap_single(row: ET.Element) -> ET.Element:
    if len(row) == 1:
        return list(row)[0]
    return row


def local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1] if "}" in name else name
