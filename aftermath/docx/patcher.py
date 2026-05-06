from __future__ import annotations

import re
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.converters.latex_to_omml import clone_element, latex_to_omml, omml_to_paragraph, wtag
from aftermath.errors import ConversionError, DocxPatchError
from aftermath.reports import empty_report, write_reports
from .reader import NS, count_ole_objects, count_omml, paragraph_text

ET.register_namespace("w", NS["w"])
ET.register_namespace("m", NS["m"])

INLINE_PATTERNS = [
    ("double-dollar", re.compile(r"\$\$(.+?)\$\$", re.DOTALL)),
    ("bracket", re.compile(r"\\\[(.+?)\\\]", re.DOTALL)),
    ("eq-tag", re.compile(r"\{\{eq:\s*(.+)\s*\}\}", re.DOTALL)),
]


def patch_docx(
    input_path: str | Path,
    output_path: str | Path,
    mode: str = "latex-delimiters",
    report_path: str | Path | None = None,
    keep_source_on_failure: bool = True,
) -> dict:
    if mode != "latex-delimiters":
        raise DocxPatchError(f"unsupported patch mode: {mode}")
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")

    with tempfile.TemporaryDirectory(prefix="aftermath-docx-") as tmp:
        tmp_path = Path(tmp)
        with zipfile.ZipFile(input_path, "r") as zf:
            zf.extractall(tmp_path)

        document_path = tmp_path / "word" / "document.xml"
        tree = ET.parse(document_path)
        root = tree.getroot()
        report = empty_report(str(input_path), str(output_path))
        set_detected_counts(report, count_omml(root), count_ole_objects(root))

        body = root.find("w:body", NS)
        if body is None:
            raise DocxPatchError("word/document.xml has no body")
        patch_body(body, report, keep_source_on_failure=keep_source_on_failure)

        tree.write(document_path, encoding="utf-8", xml_declaration=True)
        write_docx_from_dir(tmp_path, output_path)

    write_reports(report, report_path)
    return report


def patch_body(body: ET.Element, report: dict, keep_source_on_failure: bool = True) -> None:
    children = list(body)
    i = 0
    paragraph_index = 0
    while i < len(children):
        child = children[i]
        if child.tag != wtag("p"):
            i += 1
            continue
        text = paragraph_text(child)
        paragraph_index += 1

        block = find_multiline_block(children, i)
        if block:
            start, end, latex, marker, suffix = block
            report_formula(report, paragraph_index, latex, marker)
            replacement = convert_or_keep(children[start], latex, marker, report, paragraph_index)
            if replacement is not None:
                replacements = [replacement]
                if suffix.strip():
                    replacements.append(paragraph_from_text(suffix))
                replace_children(body, children[start:end + 1], replacements)
                children = list(body)
                i = start + 1
                continue
            if not keep_source_on_failure:
                replace_children(body, children[start:end + 1], [failure_paragraph(latex)])
                children = list(body)
                i = start + 1
                continue
            i = end + 1
            continue

        match = find_inline_formula(text)
        if match:
            marker, regex_match = match
            latex = regex_match.group(1).strip()
            report_formula(report, paragraph_index, latex, marker)
            patched = patch_inline_paragraph(child, regex_match, latex, marker, report, paragraph_index)
            if patched is not None:
                replace_children(body, [child], [patched])
                children = list(body)
            elif not keep_source_on_failure:
                replace_children(body, [child], [failure_paragraph(latex)])
                children = list(body)
        i += 1


def find_inline_formula(text: str):
    for marker, pattern in INLINE_PATTERNS:
        match = pattern.search(text)
        if match:
            return marker, match
    return None


def find_multiline_block(children: list[ET.Element], start_index: int):
    text = paragraph_text(children[start_index])
    stripped = text.strip()
    starts = [("double-dollar", "$$"), ("bracket", r"\[")]
    for marker, start_token in starts:
        if start_token not in stripped:
            continue
        end_token = "$$" if marker == "double-dollar" else r"\]"
        if stripped.count(start_token) >= 1 and end_token in stripped.replace(start_token, "", 1):
            return None
        formula_lines: list[str] = []
        first = stripped.split(start_token, 1)[1]
        if first:
            formula_lines.append(first)
        for j in range(start_index + 1, len(children)):
            if children[j].tag != wtag("p"):
                break
            line = paragraph_text(children[j])
            if end_token in line:
                before, suffix = line.split(end_token, 1)
                if before.strip():
                    formula_lines.append(before)
                return start_index, j, "\n".join(formula_lines).strip(), marker, suffix
            formula_lines.append(line)
    return None


def patch_inline_paragraph(paragraph: ET.Element, match: re.Match, latex: str, marker: str, report: dict, paragraph_index: int) -> ET.Element | None:
    before = match.string[:match.start()]
    after = match.string[match.end():]
    try:
        omath = latex_to_omml(latex)
    except ConversionError as exc:
        mark_failure(report, paragraph_index, latex, marker, str(exc))
        return None

    p = ET.Element(wtag("p"))
    ppr = paragraph.find("w:pPr", NS)
    if ppr is not None:
        p.append(clone_element(ppr))
    if before:
        p.append(text_run(before))
    p.append(omath)
    if after:
        p.append(text_run(after))
    mark_success(report, paragraph_index, latex, marker)
    return p


def convert_or_keep(template_paragraph: ET.Element, latex: str, marker: str, report: dict, paragraph_index: int) -> ET.Element | None:
    try:
        omath = latex_to_omml(latex)
    except ConversionError as exc:
        mark_failure(report, paragraph_index, latex, marker, str(exc))
        return None
    ppr = template_paragraph.find("w:pPr", NS)
    mark_success(report, paragraph_index, latex, marker)
    return omml_to_paragraph(omath, ppr)


def text_run(text: str) -> ET.Element:
    run = ET.Element(wtag("r"))
    t = ET.SubElement(run, wtag("t"))
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return run


def paragraph_from_text(text: str) -> ET.Element:
    p = ET.Element(wtag("p"))
    p.append(text_run(text))
    return p


def failure_paragraph(latex: str) -> ET.Element:
    return paragraph_from_text(f"[AfterMath conversion failed; source formula kept in report: {latex}]")


def replace_children(parent: ET.Element, old: list[ET.Element], new: list[ET.Element]) -> None:
    children = list(parent)
    start = children.index(old[0])
    for item in old:
        parent.remove(item)
    for offset, item in enumerate(new):
        parent.insert(start + offset, item)


def report_formula(report: dict, paragraph_index: int, latex: str, marker: str) -> None:
    report["total_latex_blocks"] += 1
    report["latex_blocks"] += 1
    index = report["total_latex_blocks"]
    report["per_formula_records"].append({
        "index": index,
        "delimiter_type": marker,
        "source_latex": latex,
        "status": "pending",
        "error_message": None,
        "paragraph_index": paragraph_index,
        "output_type": None,
        # P0 aliases.
        "marker": marker,
        "latex": latex,
    })


def current_item(report: dict, paragraph_index: int, latex: str) -> dict:
    for item in reversed(report["per_formula_records"]):
        if item["paragraph_index"] == paragraph_index and item["source_latex"] == latex:
            return item
    raise RuntimeError("report item not found")


def mark_success(report: dict, paragraph_index: int, latex: str, marker: str) -> None:
    report["converted_count"] += 1
    report["converted"] += 1
    item = current_item(report, paragraph_index, latex)
    item["status"] = "converted"
    item["output_type"] = "omml"


def mark_failure(report: dict, paragraph_index: int, latex: str, marker: str, error: str) -> None:
    report["failed_count"] += 1
    report["failed"] += 1
    item = current_item(report, paragraph_index, latex)
    item["status"] = "failed"
    item["error_message"] = error
    item["error"] = error
    item["output_type"] = "kept_source"


def set_detected_counts(report: dict, omml_count: int, ole_count: int) -> None:
    report["detected_omml_count_before"] = omml_count
    report["detected_ole_or_mathtype_like_count"] = ole_count
    report["omml_equations"] = omml_count
    report["ole_objects"] = ole_count


def write_docx_from_dir(root_dir: Path, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if output_path.exists():
        output_path.unlink()
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in root_dir.rglob("*"):
            if path.is_file():
                zf.write(path, path.relative_to(root_dir).as_posix())
