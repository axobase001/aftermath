from __future__ import annotations

from pathlib import Path

from aftermath.errors import DocxPatchError
from aftermath.reports import empty_report, write_reports
from .reader import (
    analyze_package,
    count_omml,
    enrich_report_with_package_analysis,
    read_document_xml,
    scan_latex_placeholders,
    try_word_com_counts,
)


def inspect_docx(input_path: str | Path, report_path: str | Path | None = None, with_word_com: bool = False) -> dict:
    input_path = Path(input_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")
    tree, document_xml = read_document_xml(input_path)
    root = tree.getroot()
    report = empty_report(str(input_path), None)
    omml_count = count_omml(root)
    report["detected_omml_count_before"] = omml_count
    report["omml_equations"] = omml_count

    placeholders, placeholder_counts = scan_latex_placeholders(root)
    report["placeholder_counts"] = placeholder_counts
    for item in placeholders:
        report["total_latex_blocks"] += 1
        report["latex_blocks"] += 1
        report["per_formula_records"].append({
            "index": report["total_latex_blocks"],
            "delimiter_type": item["delimiter_type"],
            "source_latex": item["source_latex"],
            "status": "detected",
            "error_message": None,
            "paragraph_index": item["paragraph_index"],
            "output_type": None,
            # P0 aliases.
            "latex": item["source_latex"],
            "marker": item["delimiter_type"],
        })

    analysis = analyze_package(input_path, root=root, document_xml=document_xml)
    enrich_report_with_package_analysis(report, analysis, report["total_latex_blocks"])

    if with_word_com:
        report.update(try_word_com_counts(input_path))

    write_reports(report, report_path)
    return report
