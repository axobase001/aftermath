from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

from aftermath.adapters.mathtype_official import convert_one as official_convert_one
from aftermath.adapters.mathtype_official import probe_mathtype
from aftermath.adapters.mathtype_official.adapter import safe_inventory, write_report
from aftermath.adapters.mathtype_ui import generate_one_ui
from aftermath.adapters.mathtype_ui.word_ole_driver import replace_doc_omaths_ui
from aftermath.adapters.mathtype_validation import validate_source
from aftermath.docx.mathtype import build_mathtype_inventory
from aftermath.errors import DocxPatchError
from aftermath.reverse import reverse_docx_to_ir


def semantic_convert_doc(
    input_path: str | Path,
    output_path: str | Path,
    engine: str = "auto",
    report_path: str | Path | None = None,
    max_equations: int | None = None,
    dry_run: bool = False,
    keep_omml_on_failure: bool = True,
    validation_required: bool = True,
    delete_invalid_output: bool = False,
    backup_each_step: int | None = None,
) -> dict:
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise DocxPatchError("output path must be different from input path")

    before = safe_inventory(input_path)
    inventory = build_mathtype_inventory(input_path, with_word_com=False)
    reverse_payload = reverse_docx_to_ir(input_path, with_word_com=True)
    capabilities = probe_mathtype()
    equations = reverse_payload["equations"]
    selected = equations[:max_equations] if max_equations else equations

    per_equation = []
    reconstructed = 0
    validated = 0
    converted = 0
    preserved_failed = 0
    failed = 0
    notes = []
    ui_generation_gate = None
    if engine == "ui-clipboard" and not dry_run and selected:
        first = selected[0]
        probe_path = Path(tempfile.gettempdir()) / f"aftermath_generate_one_ui_gate_{output_path.stem}.docx"
        try:
            probe_path.unlink()
        except OSError:
            pass
        ui_generation_gate = generate_one_ui(probe_path, latex=first.get("normalized_latex"), mathml=first.get("mathml"))
        try:
            probe_path.unlink()
        except OSError:
            pass
        if ui_generation_gate.get("status") != "success":
            notes.append("UI clipboard generate-one gate failed; document replacement is blocked.")
        else:
            replacement_timeout = max(300, len(selected) * 45 + 180)
            replacement = replace_doc_omaths_ui(input_path, output_path, selected, timeout=replacement_timeout)
            after = safe_inventory(output_path) if output_path.exists() else {}
            converted = replacement.get("converted_count", 0)
            failed = replacement.get("failed_count", 0)
            per_equation = []
            replacement_records = normalize_records(replacement.get("records", []))
            by_index = {item.get("equation_index"): item for item in replacement_records}
            for item in selected:
                record = by_index.get(item.get("equation_index"), {})
                per_equation.append({
                    "equation_index": item.get("equation_index"),
                    "paragraph_index": item.get("paragraph_index"),
                    "range_start": item.get("range_start"),
                    "range_end": item.get("range_end"),
                    "omml_hash": item.get("original_hash"),
                    "ir_status": item.get("reconstruction_status"),
                    "latex": item.get("normalized_latex"),
                    "mathml": item.get("mathml"),
                    "unsupported_features": item.get("unsupported_features", []),
                    "mathtype_validation": "valid_by_ui_clipboard_gate",
                    "replacement_status": record.get("status", "failed"),
                    "replacement_strategy": record.get("replacement_strategy"),
                    "strategy_attempts": record.get("strategy_attempts", []),
                    "object_nonempty": record.get("object_nonempty"),
                    "error": record.get("error"),
                })
            report = {
                "mode": "semantic_convert_doc",
                "input_path": str(input_path),
                "output_path": str(output_path) if output_path.exists() else None,
                "engine": engine,
                "dry_run": dry_run,
                "max_equations": max_equations,
                "keep_omml_on_failure": keep_omml_on_failure,
                "validation_required": validation_required,
                "delete_invalid_output": delete_invalid_output,
                "backup_each_step": backup_each_step,
                "capabilities": capabilities,
                "ui_generation_gate": ui_generation_gate,
                "ui_replacement": replacement,
                "before": {
                    "omaths": before.get("omaths_count"),
                    "inline_shapes": before.get("inline_shapes_count"),
                    "paragraphs": word_paragraph_count(before),
                    "mathtype_like": before.get("mathtype_like_count"),
                },
                "after": {
                    "omaths": after.get("omaths_count"),
                    "inline_shapes": after.get("inline_shapes_count"),
                    "paragraphs": word_paragraph_count(after),
                    "mathtype_like": after.get("mathtype_like_count"),
                },
                "summary": {
                    "extracted": reverse_payload["total_omml"],
                    "selected": len(selected),
                    "reconstructed": sum(1 for item in selected if item.get("reconstruction_status") in {"ok", "partial"}),
                    "validated_by_mathtype": len(selected) if ui_generation_gate.get("status") == "success" else 0,
                    "converted_to_mathtype": converted,
                    "preserved_existing_mathtype": inventory.get("mathtype_like_count", 0),
                    "preserved_failed": failed,
                    "failed": failed,
                },
                "per_equation": per_equation,
                "notes": notes,
                "status": "success" if converted == len(selected) and converted else ("partial" if converted else "failed_validation_or_generation"),
            }
            if report_path:
                write_semantic_report(report, report_path)
            return report
    for item in selected:
        ir_status = item.get("reconstruction_status")
        if ir_status in {"ok", "partial"}:
            reconstructed += 1
        validation = None
        replacement_status = "preserved"
        error = None
        if ir_status == "failed":
            failed += 1
            error = item.get("error_message") or "IR reconstruction failed"
            preserved_failed += 1
        else:
            validation = validate_source(
                mathml=item.get("mathml"),
                equation_index=item.get("equation_index"),
                capabilities=capabilities,
            )
            if validation.get("status") == "valid" and (engine != "ui-clipboard" or (ui_generation_gate or {}).get("status") == "success"):
                validated += 1
                if not dry_run:
                    # Real replacement is gated behind a proven official object generation route.
                    replacement_status = "failed"
                    error = "MathType object generation route is not confirmed; OMML preserved"
                    failed += 1
                    preserved_failed += 1
                else:
                    replacement_status = "validated_dry_run"
            else:
                preserved_failed += 1
                failed += 1
                error = validation.get("error_message") if validation else "validation failed"
        per_equation.append({
            "equation_index": item.get("equation_index"),
            "paragraph_index": item.get("paragraph_index"),
            "range_start": item.get("range_start"),
            "range_end": item.get("range_end"),
            "omml_hash": item.get("original_hash"),
            "ir_status": ir_status,
            "latex": item.get("normalized_latex"),
            "mathml": item.get("mathml"),
            "unsupported_features": item.get("unsupported_features", []),
            "mathtype_validation": validation.get("status") if validation else None,
            "replacement_status": replacement_status,
            "error": error,
        })

    output_created = False
    if not dry_run and converted:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(input_path, output_path)
        output_created = True
        notes.append("Output is currently a safe copy placeholder; real replacement requires confirmed MathType generation.")
    elif dry_run:
        notes.append("Dry-run only; no output DOCX was created.")
    else:
        notes.append("No equations passed MathType validation and generation gates; no output DOCX was created.")

    after = safe_inventory(output_path) if output_created and output_path.exists() else {}
    report = {
        "mode": "semantic_convert_doc",
        "input_path": str(input_path),
        "output_path": str(output_path) if output_created else None,
        "engine": engine,
        "dry_run": dry_run,
        "max_equations": max_equations,
        "keep_omml_on_failure": keep_omml_on_failure,
        "validation_required": validation_required,
        "delete_invalid_output": delete_invalid_output,
        "backup_each_step": backup_each_step,
        "capabilities": capabilities,
        "before": {
            "omaths": before.get("omaths_count"),
            "inline_shapes": before.get("inline_shapes_count"),
            "paragraphs": word_paragraph_count(before),
            "mathtype_like": before.get("mathtype_like_count"),
        },
        "after": {
            "omaths": after.get("omaths_count"),
            "inline_shapes": after.get("inline_shapes_count"),
            "paragraphs": word_paragraph_count(after),
            "mathtype_like": after.get("mathtype_like_count"),
        },
        "summary": {
            "extracted": reverse_payload["total_omml"],
            "selected": len(selected),
            "reconstructed": reconstructed,
            "validated_by_mathtype": validated,
            "converted_to_mathtype": converted,
            "preserved_existing_mathtype": inventory.get("mathtype_like_count", 0),
            "preserved_failed": preserved_failed,
            "failed": failed,
        },
        "per_equation": per_equation,
        "notes": notes,
        "ui_generation_gate": ui_generation_gate,
        "status": status_for(converted, reconstructed, selected),
    }
    if report_path:
        write_semantic_report(report, report_path)
    return report


def generate_one(
    out_path: str | Path,
    latex: str | None = None,
    mathml_path: str | Path | None = None,
    report_path: str | Path | None = None,
) -> dict:
    report = official_convert_one(out_path, latex=latex, mathml_path=mathml_path, report_path=report_path)
    report.setdefault("notes", []).append("semantic generate-one requires a confirmed official MathType insertion route.")
    if report_path:
        write_report(report, report_path)
    return report


def write_semantic_report(report: dict, report_path: str | Path) -> None:
    path = Path(report_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = path.with_suffix(".md")
    lines = [
        "# AfterMath Semantic MathType Conversion Report",
        "",
        f"- Input: `{report.get('input_path')}`",
        f"- Output: `{report.get('output_path')}`",
        f"- Engine: {report.get('engine')}",
        f"- Status: {report.get('status')}",
        f"- Dry-run: {report.get('dry_run')}",
        "",
        "## Before / After",
        "",
        f"- OMaths: {report['before'].get('omaths')} / {report['after'].get('omaths')}",
        f"- InlineShapes: {report['before'].get('inline_shapes')} / {report['after'].get('inline_shapes')}",
        f"- Paragraphs: {report['before'].get('paragraphs')} / {report['after'].get('paragraphs')}",
        f"- MathType-like: {report['before'].get('mathtype_like')} / {report['after'].get('mathtype_like')}",
        "",
        "## Summary",
        "",
    ]
    for key, value in report.get("summary", {}).items():
        lines.append(f"- {key}: {value}")
    lines.extend(["", "## Notes", ""])
    for note in report.get("notes", []):
        lines.append(f"- {note}")
    lines.extend(["", "## Equations", ""])
    for item in report.get("per_equation", []):
        lines.append(
            f"- #{item.get('equation_index')} paragraph {item.get('paragraph_index')}: "
            f"IR={item.get('ir_status')}, MathType={item.get('mathtype_validation')}, "
            f"replacement={item.get('replacement_status')}, strategy={item.get('replacement_strategy')}"
        )
        if item.get("error"):
            lines.append(f"  Error: {item['error']}")
        for attempt in item.get("strategy_attempts", []):
            lines.append(f"  - {attempt.get('strategy')}: {attempt.get('status')}")
    md.write_text("\n".join(lines) + "\n", encoding="utf-8")


def status_for(converted: int, reconstructed: int, selected: list[dict]) -> str:
    if converted and converted == len(selected):
        return "success"
    if converted:
        return "partial"
    if reconstructed:
        return "failed_validation_or_generation"
    return "failed"


def word_paragraph_count(inventory: dict) -> int | None:
    return inventory.get("paragraphs_count") or inventory.get("paragraph_count")


def normalize_records(records) -> list[dict]:
    if isinstance(records, dict):
        records = [records]
    if not isinstance(records, list):
        return []
    return [item for item in records if isinstance(item, dict)]
