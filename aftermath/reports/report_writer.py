from __future__ import annotations

import json
from pathlib import Path
from typing import Any


def empty_report(input_path: str | None = None, output_path: str | None = None) -> dict[str, Any]:
    records: list[dict[str, Any]] = []
    return {
        "input_path": input_path,
        "output_path": output_path,
        "total_latex_blocks": 0,
        "converted_count": 0,
        "failed_count": 0,
        "fallback_count": 0,
        "detected_omml_count_before": 0,
        "detected_ole_or_mathtype_like_count": 0,
        "per_formula_records": records,
        # Backward-compatible aliases for P0 reports/tests.
        "input": input_path,
        "output": output_path,
        "latex_blocks": 0,
        "converted": 0,
        "failed": 0,
        "fallback": 0,
        "omml_equations": 0,
        "ole_objects": 0,
    }


def write_json_report(report: dict[str, Any], path: str | Path) -> None:
    Path(path).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")


def write_markdown_report(report: dict[str, Any], path: str | Path) -> None:
    lines = [
        "# AfterMath Report",
        "",
        "AfterMath patches LaTeX placeholders into editable Word OMML equations.",
        "Failed equations are kept in the source document and recorded here.",
        "",
        f"- Input: `{report.get('input_path')}`",
        f"- Output: `{report.get('output_path')}`",
        f"- LaTeX blocks: {report.get('total_latex_blocks', 0)}",
        f"- Converted to OMML: {report.get('converted_count', 0)}",
        f"- Failed and kept as source: {report.get('failed_count', 0)}",
        f"- Fallback outputs: {report.get('fallback_count', 0)}",
        f"- Existing OMML equations before patch: {report.get('detected_omml_count_before', 0)}",
        f"- OLE / MathType-like objects detected: {report.get('detected_ole_or_mathtype_like_count', 0)}",
        "",
        "## Formula Records",
        "",
    ]
    for item in report.get("per_formula_records", []):
        status = item.get("status", "unknown")
        formula = item.get("source_latex", "")
        output_type = item.get("output_type", "unknown")
        lines.append(
            f"- #{item.get('index')} `{status}` ({output_type}) at paragraph "
            f"{item.get('paragraph_index')} via `{item.get('delimiter_type')}`"
        )
        lines.append(f"  Source: `{formula}`")
        if item.get("error_message"):
            lines.append(f"  Error: {item['error_message']}")
    Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_reports(report: dict[str, Any], report_path: str | Path | None) -> None:
    if not report_path:
        return
    json_path = Path(report_path)
    json_path.parent.mkdir(parents=True, exist_ok=True)
    write_json_report(report, json_path)
    md_path = json_path.with_suffix(".md")
    write_markdown_report(report, md_path)
