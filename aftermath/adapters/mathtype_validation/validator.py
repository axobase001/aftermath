from __future__ import annotations

import json
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.adapters.mathtype_official import probe_mathtype
from aftermath.converters.latex_to_omml import latex_to_omml
from aftermath.equation_ir.omml_reader import omml_to_ir_record


def validate_source(
    latex: str | None = None,
    mathml: str | None = None,
    mathml_path: str | Path | None = None,
    capabilities: dict | None = None,
    equation_index: int | None = None,
) -> dict:
    capabilities = capabilities or probe_mathtype()
    source_type = "latex" if latex is not None else "mathml"
    source_text = latex if latex is not None else mathml
    if mathml_path is not None:
        source_type = "mathml"
        source_text = Path(mathml_path).read_text(encoding="utf-8")

    record = {
        "equation_index": equation_index,
        "input_type": source_type,
        "mathtype_parse_ok": False,
        "roundtrip_ok": False,
        "canonical_similarity": 0.0,
        "unsupported_features": [],
        "status": "invalid",
        "engine": capabilities.get("recommended_engine", "unavailable"),
        "error_message": None,
        "notes": [],
    }
    if not source_text:
        record["error_message"] = "empty source"
        return record

    local_parse = parse_source_locally(source_type, source_text)
    record["local_source_parse_ok"] = local_parse["ok"]
    if not local_parse["ok"]:
        record["error_message"] = local_parse["error"]
        return record

    if capabilities.get("recommended_engine") == "unavailable":
        record["notes"].append("No MathType SDK, UI automation, clipboard, or Word add-in validation route is confirmed.")
        record["error_message"] = "mathtype validation unavailable"
        return record

    record["notes"].append("MathType validation route is detected but not enabled without a confirmed roundtrip adapter.")
    record["error_message"] = "mathtype roundtrip adapter not implemented"
    return record


def validate_batch(ir_path: str | Path, out_path: str | Path | None = None, capabilities: dict | None = None) -> dict:
    capabilities = capabilities or probe_mathtype()
    payload = json.loads(Path(ir_path).read_text(encoding="utf-8"))
    records = []
    for item in payload.get("equations", []):
        records.append(validate_source(
            mathml=item.get("mathml"),
            capabilities=capabilities,
            equation_index=item.get("equation_index"),
        ))
    report = {
        "input_path": str(ir_path),
        "engine": capabilities.get("recommended_engine", "unavailable"),
        "total": len(records),
        "valid_count": sum(1 for item in records if item["status"] == "valid"),
        "partial_count": sum(1 for item in records if item["status"] == "partial"),
        "invalid_count": sum(1 for item in records if item["status"] == "invalid"),
        "capabilities": capabilities,
        "records": records,
    }
    if out_path:
        write_validation_report(report, out_path)
    return report


def write_validation_report(report: dict, out_path: str | Path) -> None:
    path = Path(out_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = path.with_suffix(".md")
    lines = [
        "# AfterMath MathType Validation Report",
        "",
        f"- Engine: {report.get('engine')}",
        f"- Total: {report.get('total')}",
        f"- Valid: {report.get('valid_count')}",
        f"- Partial: {report.get('partial_count')}",
        f"- Invalid: {report.get('invalid_count')}",
        "",
        "## Records",
        "",
    ]
    for item in report.get("records", []):
        lines.append(
            f"- #{item.get('equation_index')}: {item.get('status')} "
            f"({item.get('error_message') or 'no error'})"
        )
    md.write_text("\n".join(lines) + "\n", encoding="utf-8")


def parse_source_locally(source_type: str, source_text: str) -> dict:
    if source_type == "mathml":
        try:
            ET.fromstring(source_text)
        except ET.ParseError as exc:
            return {"ok": False, "error": str(exc)}
        return {"ok": True, "error": None}
    try:
        omml = latex_to_omml(source_text)
        omml_to_ir_record(omml)
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    return {"ok": True, "error": None}
