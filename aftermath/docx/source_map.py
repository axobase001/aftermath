from __future__ import annotations

import json
from pathlib import Path
from xml.etree import ElementTree as ET
import zipfile

SOURCE_MAP_PART = "word/customXml/aftermath_equations.xml"
AFTERMATH_NS = "https://aftermath.dev/schema/equations/1"

ET.register_namespace("am", AFTERMATH_NS)


def build_source_map(records: list[dict], version: str, target_type: str) -> bytes:
    root = ET.Element(f"{{{AFTERMATH_NS}}}equations", {
        "created_by": "AfterMath",
        "version": version,
        "target_type": target_type,
    })
    for item in records:
        if item.get("status") != "converted":
            continue
        eq = ET.SubElement(root, f"{{{AFTERMATH_NS}}}equation", {
            "equation_id": item.get("equation_id") or f"aftermath-eq-{item.get('index', 0):04d}",
            "paragraph_index": str(item.get("paragraph_index")),
            "delimiter_type": str(item.get("delimiter_type")),
            "target_type": target_type,
            "created_by_after_math_version": version,
        })
        source = ET.SubElement(eq, f"{{{AFTERMATH_NS}}}source_latex")
        source.text = item.get("source_latex") or ""
        digest = ET.SubElement(eq, f"{{{AFTERMATH_NS}}}generated_omml_hash")
        digest.text = item.get("generated_omml_hash") or ""
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def read_source_map(docx_path: str | Path) -> list[dict]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        if SOURCE_MAP_PART not in zf.namelist():
            return []
        data = zf.read(SOURCE_MAP_PART)
    root = ET.fromstring(data)
    records: list[dict] = []
    for eq in root.findall(f".//{{{AFTERMATH_NS}}}equation"):
        source = eq.find(f"{{{AFTERMATH_NS}}}source_latex")
        digest = eq.find(f"{{{AFTERMATH_NS}}}generated_omml_hash")
        records.append({
            "equation_id": eq.attrib.get("equation_id"),
            "source_latex": source.text if source is not None else "",
            "generated_omml_hash": digest.text if digest is not None else "",
            "paragraph_index": int(eq.attrib.get("paragraph_index", "0")),
            "delimiter_type": eq.attrib.get("delimiter_type"),
            "created_by_after_math_version": eq.attrib.get("created_by_after_math_version"),
            "target_type": eq.attrib.get("target_type"),
        })
    return records


def write_source_json(docx_path: str | Path, out_path: str | Path) -> dict:
    records = read_source_map(docx_path)
    payload = {
        "input_path": str(docx_path),
        "source_map_part": SOURCE_MAP_PART,
        "equation_count": len(records),
        "equations": records,
    }
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


def write_roundtrip_markdown(docx_path: str | Path, out_path: str | Path) -> dict:
    records = read_source_map(docx_path)
    lines = ["# AfterMath Roundtrip", ""]
    for item in records:
        lines.extend([
            f"## {item.get('equation_id')}",
            "",
            "$$",
            item.get("source_latex") or "",
            "$$",
            "",
        ])
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines), encoding="utf-8")
    return {
        "input_path": str(docx_path),
        "output_path": str(out_path),
        "equation_count": len(records),
    }
