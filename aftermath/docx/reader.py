from __future__ import annotations

import json
import os
import re
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

NS = {
    "w": W_NS,
    "m": M_NS,
    "o": O_NS,
    "r": R_NS,
    "v": V_NS,
}

PLACEHOLDER_PATTERNS = [
    ("double-dollar", re.compile(r"\$\$(.+?)\$\$", re.DOTALL)),
    ("bracket", re.compile(r"\\\[(.+?)\\\]", re.DOTALL)),
    ("eq-tag", re.compile(r"\{\{eq:\s*(.+)\s*\}\}", re.DOTALL)),
]

MATHTYPE_MARKERS = ("Equation.DSMT", "MathType", "MathType Equation", "Equation.3")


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


def scan_latex_placeholders(root: ET.Element) -> tuple[list[dict], dict[str, int]]:
    records: list[dict] = []
    counts = {name: 0 for name, _ in PLACEHOLDER_PATTERNS}
    body = root.find("w:body", NS)
    if body is None:
        return records, counts

    children = list(body)
    i = 0
    paragraph_index = 0
    while i < len(children):
        child = children[i]
        if child.tag != f"{{{W_NS}}}p":
            i += 1
            continue
        paragraph_index += 1

        block = find_multiline_placeholder(children, i)
        if block:
            start, end, latex, delimiter_type = block
            counts[delimiter_type] += 1
            records.append({
                "index": len(records) + 1,
                "delimiter_type": delimiter_type,
                "source_latex": latex,
                "paragraph_index": paragraph_index,
                "start_paragraph_index": start,
                "end_paragraph_index": end,
            })
            i = end + 1
            continue

        text = paragraph_text(child)
        for delimiter_type, pattern in PLACEHOLDER_PATTERNS:
            match = pattern.search(text)
            if match:
                counts[delimiter_type] += 1
                records.append({
                    "index": len(records) + 1,
                    "delimiter_type": delimiter_type,
                    "source_latex": match.group(1).strip(),
                    "paragraph_index": paragraph_index,
                    "start_paragraph_index": i,
                    "end_paragraph_index": i,
                })
                break
        i += 1
    return records, counts


def find_multiline_placeholder(children: list[ET.Element], start_index: int):
    text = paragraph_text(children[start_index])
    stripped = text.strip()
    starts = [("double-dollar", "$$"), ("bracket", r"\[")]
    for delimiter_type, start_token in starts:
        if start_token not in stripped:
            continue
        end_token = "$$" if delimiter_type == "double-dollar" else r"\]"
        if stripped.count(start_token) >= 1 and end_token in stripped.replace(start_token, "", 1):
            return None
        formula_lines: list[str] = []
        first = stripped.split(start_token, 1)[1]
        if first:
            formula_lines.append(first)
        for j in range(start_index + 1, len(children)):
            if children[j].tag != f"{{{W_NS}}}p":
                break
            line = paragraph_text(children[j])
            if end_token in line:
                before, _suffix = line.split(end_token, 1)
                if before.strip():
                    formula_lines.append(before)
                return start_index, j, "\n".join(formula_lines).strip(), delimiter_type
            formula_lines.append(line)
    return None


def analyze_package(docx_path: str | Path, root: ET.Element | None = None, document_xml: bytes | None = None) -> dict:
    docx_path = Path(docx_path)
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = zf.namelist()
        embedded_parts = [name for name in names if name.startswith("word/embeddings/")]
        rel_records = []
        ole_relationship_count = 0
        for info in zf.infolist():
            if not info.filename.endswith(".rels"):
                continue
            data = zf.read(info.filename)
            try:
                rel_root = ET.fromstring(data)
            except ET.ParseError:
                continue
            for rel in rel_root.findall(f".//{{{REL_NS}}}Relationship"):
                rel_type = rel.attrib.get("Type", "")
                target = rel.attrib.get("Target", "")
                is_ole = "oleObject" in rel_type or target.startswith("embeddings/")
                if is_ole:
                    ole_relationship_count += 1
                rel_records.append({
                    "part": info.filename,
                    "id": rel.attrib.get("Id"),
                    "type": rel_type,
                    "target": target,
                    "is_ole": is_ole,
                })

        if document_xml is None and "word/document.xml" in names:
            document_xml = zf.read("word/document.xml")

    document_text = (document_xml or b"").decode("utf-8", errors="ignore")
    raw_mathtype_hits = sum(document_text.count(marker) for marker in MATHTYPE_MARKERS)

    ole_records = []
    w_object_count = 0
    if root is not None:
        w_object_count = len(root.findall(".//w:object", NS))
        for index, elem in enumerate(root.findall(".//o:OLEObject", NS), start=1):
            attrs = {local_name(key): value for key, value in elem.attrib.items()}
            marker_text = " ".join(str(value) for value in attrs.values())
            mathtype_like = is_mathtype_like(marker_text)
            ole_records.append({
                "index": index,
                "prog_id": attrs.get("ProgID") or attrs.get("ProgId"),
                "class_type": attrs.get("ClassType"),
                "shape_id": attrs.get("ShapeID"),
                "relationship_id": attrs.get("id"),
                "mathtype_like": mathtype_like,
            })

    ole_object_count = len(ole_records)
    mathtype_like_count = sum(1 for item in ole_records if item["mathtype_like"])
    if mathtype_like_count == 0:
        mathtype_like_count = raw_mathtype_hits

    has_ole = ole_object_count > 0 or ole_relationship_count > 0 or bool(embedded_parts)
    has_mathtype_like = mathtype_like_count > 0
    return {
        "ole_object_count": ole_object_count,
        "mathtype_like_count": mathtype_like_count,
        "embedded_binary_parts": embedded_parts,
        "embedded_binary_part_count": len(embedded_parts),
        "ole_relationship_count": ole_relationship_count,
        "ole_relationships": [item for item in rel_records if item["is_ole"]],
        "w_object_count": w_object_count,
        "has_ole": has_ole,
        "has_mathtype_like": has_mathtype_like,
        "ole_objects": ole_records,
    }


def enrich_report_with_package_analysis(report: dict, analysis: dict, total_latex_blocks: int) -> None:
    report["ole_object_count"] = analysis["ole_object_count"]
    report["mathtype_like_count"] = analysis["mathtype_like_count"]
    report["embedded_binary_parts"] = analysis["embedded_binary_parts"]
    report["embedded_binary_part_count"] = analysis["embedded_binary_part_count"]
    report["ole_relationship_count"] = analysis["ole_relationship_count"]
    report["ole_relationships"] = analysis["ole_relationships"]
    report["w_object_count"] = analysis["w_object_count"]
    report["has_ole"] = analysis["has_ole"]
    report["has_mathtype_like"] = analysis["has_mathtype_like"]
    report["ole_objects_detail"] = analysis["ole_objects"]
    report["detected_ole_or_mathtype_like_count"] = max(
        analysis["ole_object_count"],
        analysis["mathtype_like_count"],
        analysis["ole_relationship_count"],
    )
    report["ole_objects"] = report["detected_ole_or_mathtype_like_count"]
    if analysis["has_ole"] or analysis["has_mathtype_like"]:
        report["patch_safety_level"] = "cautious" if total_latex_blocks else "no_rewrite_recommended"
    else:
        report["patch_safety_level"] = "safe"


def try_word_com_counts(docx_path: str | Path) -> dict:
    script = r"""
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8
$path = $env:AFTERMATH_DOCX_PATH
$word = $null
$doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($path, $false, $true)
    [pscustomobject]@{
    word_com_available = $true
    word_com_opened = $true
    omaths_count = $doc.OMaths.Count
    inline_shapes_count = $doc.InlineShapes.Count
    shapes_count = $doc.Shapes.Count
    paragraphs_count = $doc.Paragraphs.Count
    word_com_error = $null
  } | ConvertTo-Json -Compress
} catch {
  [pscustomobject]@{
    word_com_available = $true
    word_com_opened = $false
    omaths_count = $null
    inline_shapes_count = $null
    shapes_count = $null
    paragraphs_count = $null
    word_com_error = $_.Exception.Message
  } | ConvertTo-Json -Compress
} finally {
  if ($doc -ne $null) { $doc.Close($false) | Out-Null }
  if ($word -ne $null) { $word.Quit() | Out-Null }
}
"""
    env = os.environ.copy()
    env["AFTERMATH_DOCX_PATH"] = str(docx_path)
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", script],
            text=True,
            encoding="utf-8",
            errors="replace",
            capture_output=True,
            timeout=60,
            env=env,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        return {
            "word_com_available": False,
            "word_com_opened": False,
            "omaths_count": None,
            "inline_shapes_count": None,
            "shapes_count": None,
            "paragraphs_count": None,
            "word_com_error": str(exc),
        }
    if result.returncode != 0 or not result.stdout.strip():
        return {
            "word_com_available": False,
            "word_com_opened": False,
            "omaths_count": None,
            "inline_shapes_count": None,
            "shapes_count": None,
            "paragraphs_count": None,
            "word_com_error": result.stderr.strip() or "Word COM probe failed",
        }
    try:
        return json.loads(result.stdout)
    except json.JSONDecodeError as exc:
        return {
            "word_com_available": False,
            "word_com_opened": False,
            "omaths_count": None,
            "inline_shapes_count": None,
            "shapes_count": None,
            "paragraphs_count": None,
            "word_com_error": str(exc),
        }


def local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1] if "}" in name else name


def is_mathtype_like(text: str) -> bool:
    return any(marker.lower() in text.lower() for marker in MATHTYPE_MARKERS)
