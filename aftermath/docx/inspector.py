from __future__ import annotations

import re
from pathlib import Path

from aftermath.reports import empty_report, write_reports
from aftermath.errors import DocxPatchError
from .reader import count_ole_objects, count_omml, direct_body_paragraphs, paragraph_text, read_document_xml

PATTERNS = [
    re.compile(r"\$\$(.+?)\$\$", re.DOTALL),
    re.compile(r"\\\[(.+?)\\\]", re.DOTALL),
    re.compile(r"\{\{eq:\s*(.+)\s*\}\}", re.DOTALL),
]


def inspect_docx(input_path: str | Path, report_path: str | Path | None = None) -> dict:
    input_path = Path(input_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")
    tree, _ = read_document_xml(input_path)
    root = tree.getroot()
    report = empty_report(str(input_path), None)
    omml_count = count_omml(root)
    ole_count = count_ole_objects(root)
    report["detected_omml_count_before"] = omml_count
    report["detected_ole_or_mathtype_like_count"] = ole_count
    report["omml_equations"] = omml_count
    report["ole_objects"] = ole_count

    for idx, paragraph in enumerate(direct_body_paragraphs(root), start=1):
        text = paragraph_text(paragraph)
        for delimiter_index, pattern in enumerate(PATTERNS):
            for match in pattern.finditer(text):
                report["total_latex_blocks"] += 1
                report["latex_blocks"] += 1
                delimiter_type = ["double-dollar", "bracket", "eq-tag"][delimiter_index]
                report["per_formula_records"].append({
                    "index": report["total_latex_blocks"],
                    "delimiter_type": delimiter_type,
                    "source_latex": match.group(1).strip(),
                    "status": "detected",
                    "error_message": None,
                    "paragraph_index": idx,
                    "output_type": None,
                    # P0 aliases.
                    "latex": match.group(1).strip(),
                    "marker": delimiter_type,
                })

    write_reports(report, report_path)
    return report
