from __future__ import annotations

import re
import hashlib
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.converters.latex_to_omml import clone_element, latex_to_omml, omml_to_paragraph, wtag
from aftermath.errors import ConversionError, DocxPatchError
from aftermath.reports import empty_report, write_reports
from aftermath import __version__
from .source_map import SOURCE_MAP_PART, build_source_map
from .reader import (
    NS,
    analyze_package,
    count_omml,
    enrich_report_with_package_analysis,
    paragraph_text,
    read_document_xml,
    scan_latex_placeholders,
)

ET.register_namespace("w", NS["w"])
ET.register_namespace("m", NS["m"])
ET.register_namespace("o", NS["o"])
ET.register_namespace("r", NS["r"])
ET.register_namespace("v", NS["v"])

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
    copy_if_noop: bool = False,
    preserve_ole: bool = False,
    target: str = "omml",
) -> dict:
    if mode != "latex-delimiters":
        raise DocxPatchError(f"unsupported patch mode: {mode}")
    if target not in {"omml", "mathtype-compatible"}:
        raise DocxPatchError(f"unsupported patch target: {target}")
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise DocxPatchError("output path must be different from input path")

    tree, document_xml = read_document_xml(input_path)
    root = tree.getroot()
    report = empty_report(str(input_path), str(output_path))
    report["target"] = target
    report["preserve_ole"] = bool(preserve_ole)
    report["detected_omml_count_before"] = count_omml(root)
    report["omml_equations"] = report["detected_omml_count_before"]

    placeholders, placeholder_counts = scan_latex_placeholders(root)
    report["placeholder_counts"] = placeholder_counts
    analysis = analyze_package(input_path, root=root, document_xml=document_xml)
    enrich_report_with_package_analysis(report, analysis, len(placeholders))

    if not placeholders:
        report["output_path"] = str(output_path) if copy_if_noop else None
        report["output"] = report["output_path"]
        report["patch_action"] = "copied_noop" if copy_if_noop else "noop_no_write"
        report["copied_input"] = bool(copy_if_noop)
        report["message"] = "no placeholders found; document left unchanged"
        if copy_if_noop:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(input_path, output_path)
        write_reports(report, report_path)
        return report

    body = root.find("w:body", NS)
    if body is None:
        raise DocxPatchError("word/document.xml has no body")
    modified = patch_body(body, report, keep_source_on_failure=keep_source_on_failure)

    if modified:
        document_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        extra_entries = {}
        if target == "mathtype-compatible":
            extra_entries[SOURCE_MAP_PART] = build_source_map(
                report["per_formula_records"],
                version=__version__,
                target_type=target,
            )
            report["source_map_part"] = SOURCE_MAP_PART
            report["source_map_equation_count"] = report["converted_count"]
            report["preview_generated"] = False
        write_docx_preserving_package(input_path, output_path, document_xml, extra_entries=extra_entries)
        report["patch_action"] = "patched_document_xml_only"
        report["message"] = "patched placeholders; all other docx package parts preserved"
    else:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(input_path, output_path)
        report["patch_action"] = "copied_no_changes"
        report["copied_input"] = True
        report["message"] = "placeholders found but no XML changes were made; copied original document"

    write_reports(report, report_path)
    return report


def patch_body(body: ET.Element, report: dict, keep_source_on_failure: bool = True) -> bool:
    children = list(body)
    i = 0
    paragraph_index = 0
    modified = False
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
                modified = True
                i = start + 1
                continue
            if not keep_source_on_failure:
                replace_children(body, children[start:end + 1], [failure_paragraph(latex)])
                children = list(body)
                modified = True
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
                modified = True
            elif not keep_source_on_failure:
                replace_children(body, [child], [failure_paragraph(latex)])
                children = list(body)
                modified = True
        i += 1
    return modified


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
    mark_success(report, paragraph_index, latex, marker, omath)
    return p


def convert_or_keep(template_paragraph: ET.Element, latex: str, marker: str, report: dict, paragraph_index: int) -> ET.Element | None:
    try:
        omath = latex_to_omml(latex)
    except ConversionError as exc:
        mark_failure(report, paragraph_index, latex, marker, str(exc))
        return None
    ppr = template_paragraph.find("w:pPr", NS)
    mark_success(report, paragraph_index, latex, marker, omath)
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


def mark_success(report: dict, paragraph_index: int, latex: str, marker: str, omath: ET.Element | None = None) -> None:
    report["converted_count"] += 1
    report["converted"] += 1
    item = current_item(report, paragraph_index, latex)
    item["status"] = "converted"
    item["output_type"] = "omml"
    item["equation_id"] = f"aftermath-eq-{item['index']:04d}"
    if omath is not None:
        data = ET.tostring(omath, encoding="utf-8")
        item["generated_omml_hash"] = "sha256:" + hashlib.sha256(data).hexdigest()


def mark_failure(report: dict, paragraph_index: int, latex: str, marker: str, error: str) -> None:
    report["failed_count"] += 1
    report["failed"] += 1
    item = current_item(report, paragraph_index, latex)
    item["status"] = "failed"
    item["error_message"] = error
    item["error"] = error
    item["output_type"] = "kept_source"


def write_docx_preserving_package(
    input_path: Path,
    output_path: Path,
    document_xml: bytes,
    extra_entries: dict[str, bytes] | None = None,
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_file = tempfile.NamedTemporaryFile(
        prefix=f"{output_path.name}.",
        suffix=".tmp",
        dir=output_path.parent,
        delete=False,
    )
    temp_path = Path(temp_file.name)
    temp_file.close()
    try:
        with zipfile.ZipFile(input_path, "r") as source:
            with zipfile.ZipFile(temp_path, "w") as target:
                for info in source.infolist():
                    if extra_entries and info.filename in extra_entries:
                        continue
                    data = document_xml if info.filename == "word/document.xml" else source.read(info.filename)
                    target.writestr(info, data)
                for arcname, data in (extra_entries or {}).items():
                    target.writestr(arcname, data)
        temp_path.replace(output_path)
    except Exception:
        if temp_path.exists():
            temp_path.unlink()
        raise
