from __future__ import annotations

import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"

NS = {
    "w": W_NS,
    "m": M_NS,
    "o": O_NS,
}


def read_document_xml(docx_path: str | Path) -> tuple[ET.ElementTree, bytes]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        data = zf.read("word/document.xml")
    return ET.ElementTree(ET.fromstring(data)), data


def paragraph_text(paragraph: ET.Element) -> str:
    return "".join(t.text or "" for t in paragraph.findall(".//w:t", NS))


def direct_body_paragraphs(root: ET.Element) -> list[ET.Element]:
    body = root.find("w:body", NS)
    if body is None:
        return []
    return [child for child in list(body) if child.tag == f"{{{W_NS}}}p"]


def count_omml(root: ET.Element) -> int:
    return len(root.findall(".//m:oMath", NS)) + len(root.findall(".//m:oMathPara", NS))


def count_ole_objects(root: ET.Element) -> int:
    return len(root.findall(".//o:OLEObject", NS))


def list_package_parts(docx_path: str | Path) -> list[str]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return zf.namelist()
