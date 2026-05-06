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
        "placeholder_counts": {
            "double-dollar": 0,
            "bracket": 0,
            "eq-tag": 0,
        },
        "ole_object_count": 0,
        "mathtype_like_count": 0,
        "embedded_binary_parts": [],
        "embedded_binary_part_count": 0,
        "ole_relationship_count": 0,
        "ole_relationships": [],
        "w_object_count": 0,
        "has_ole": False,
        "has_mathtype_like": False,
        "patch_safety_level": "safe",
        "patch_action": None,
        "target": "omml",
        "preserve_ole": False,
        "message": None,
        "copied_input": False,
        "source_map_part": None,
        "source_map_equation_count": 0,
        "preview_generated": False,
        "word_com_available": None,
        "word_com_opened": None,
        "omaths_count": None,
        "inline_shapes_count": None,
        "shapes_count": None,
        "word_com_error": None,
        "ole_objects_detail": [],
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
        f"- Embedded binary parts: {report.get('embedded_binary_part_count', 0)}",
        f"- Patch safety level: {report.get('patch_safety_level')}",
        f"- Patch action: {report.get('patch_action')}",
        f"- Target: {report.get('target')}",
        "",
    ]
    if report.get("message"):
        lines.extend(["## Message", "", str(report["message"]), ""])
    if report.get("embedded_binary_parts"):
        lines.extend(["## Embedded Binary Parts", ""])
        for part in report["embedded_binary_parts"]:
            lines.append(f"- `{part}`")
        lines.append("")
    lines.extend(["## Formula Records", ""])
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
