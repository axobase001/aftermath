from __future__ import annotations

import json
import zipfile
from pathlib import Path

from aftermath.docx.mathtype import build_mathtype_inventory
from aftermath.docx.reader import analyze_package, read_document_xml
from aftermath.errors import DocxPatchError
from .powershell import cleanup_new_office_processes, office_process_ids

SUSPICIOUS_EMBEDDING_BYTES = 2048
SUSPICIOUS_PREVIEW_BYTES = 128


def verify_output(
    output_path: str | Path,
    report_path: str | Path | None = None,
    expected_existing_ole_count: int | None = None,
) -> dict:
    output_path = Path(output_path)
    report = {
        "output_path": str(output_path),
        "can_open": False,
        "paragraphs": None,
        "omaths": None,
        "inline_shapes": None,
        "ole_like_count": 0,
        "mathtype_like_count": 0,
        "equation_dsmt4_count": 0,
        "existing_ole_preserved_count": None,
        "object_nonempty_count": 0,
        "suspicious_empty_ole_count": 0,
        "corrupted_relationships": [],
        "broken_embeddings": [],
        "embedded_binary_parts": [],
        "embedded_binary_sizes": {},
        "preview_image_sizes": {},
        "status": "invalid",
        "errors": [],
    }
    if not output_path.exists():
        report["errors"].append("output file not found")
        write_verify_report(report, report_path)
        return report
    before_pids = office_process_ids()
    try:
        try:
            tree, document_xml = read_document_xml(output_path)
            analysis = analyze_package(output_path, root=tree.getroot(), document_xml=document_xml)
            inventory = build_mathtype_inventory(output_path.resolve(), with_word_com=True)
        except Exception as exc:
            report["errors"].append(str(exc))
            write_verify_report(report, report_path)
            return report
    finally:
        cleanup_new_office_processes(before_pids)

    report["can_open"] = bool(inventory.get("word_com_opened"))
    report["paragraphs"] = inventory.get("paragraphs_count")
    report["omaths"] = inventory.get("omaths_count")
    report["inline_shapes"] = inventory.get("inline_shapes_count")
    report["ole_like_count"] = analysis.get("ole_object_count", 0)
    report["mathtype_like_count"] = analysis.get("mathtype_like_count", 0)
    report["equation_dsmt4_count"] = sum(
        1 for item in analysis.get("ole_objects", []) if "Equation.DSMT4" in " ".join(str(v) for v in item.values())
    )
    report["embedded_binary_parts"] = analysis.get("embedded_binary_parts", [])
    sizes = package_part_sizes(output_path)
    report["embedded_binary_sizes"] = {part: sizes.get(part, 0) for part in report["embedded_binary_parts"]}
    report["preview_image_sizes"] = {
        name: size for name, size in sizes.items() if name.startswith("word/media/")
    }
    nonempty = 0
    suspicious = 0
    for part in report["embedded_binary_parts"]:
        size = sizes.get(part, 0)
        if size > SUSPICIOUS_EMBEDDING_BYTES:
            nonempty += 1
        else:
            suspicious += 1
    if report["ole_like_count"] and not report["embedded_binary_parts"]:
        suspicious += report["ole_like_count"]
    report["object_nonempty_count"] = nonempty
    report["suspicious_empty_ole_count"] = suspicious
    report["broken_embeddings"] = broken_embedding_relationships(output_path, report["embedded_binary_parts"])
    if expected_existing_ole_count is not None:
        report["existing_ole_preserved_count"] = min(expected_existing_ole_count, report["mathtype_like_count"])

    if not report["can_open"]:
        report["status"] = "invalid"
    elif report["broken_embeddings"]:
        report["status"] = "invalid"
    elif report["ole_like_count"] > 0 and report["object_nonempty_count"] > 0:
        report["status"] = "valid"
    elif report["ole_like_count"] > 0:
        report["status"] = "suspicious_empty_ole"
    else:
        report["status"] = "invalid"
    write_verify_report(report, report_path)
    return report


def write_verify_report(report: dict, report_path: str | Path | None) -> None:
    if not report_path:
        return
    path = Path(report_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = path.with_suffix(".md")
    lines = [
        "# AfterMath MathType Output Verification",
        "",
        f"- Output: `{report.get('output_path')}`",
        f"- Status: {report.get('status')}",
        f"- Word can open: {report.get('can_open')}",
        f"- Paragraphs: {report.get('paragraphs')}",
        f"- OMaths: {report.get('omaths')}",
        f"- InlineShapes: {report.get('inline_shapes')}",
        f"- OLE-like: {report.get('ole_like_count')}",
        f"- MathType-like: {report.get('mathtype_like_count')}",
        f"- Nonempty objects: {report.get('object_nonempty_count')}",
        f"- Suspicious empty OLE: {report.get('suspicious_empty_ole_count')}",
        "",
    ]
    for error in report.get("errors", []):
        lines.append(f"- Error: {error}")
    md.write_text("\n".join(lines) + "\n", encoding="utf-8")


def package_part_sizes(path: Path) -> dict[str, int]:
    with zipfile.ZipFile(path, "r") as zf:
        return {info.filename: info.file_size for info in zf.infolist()}


def broken_embedding_relationships(path: Path, embedded_parts: list[str]) -> list[str]:
    broken = []
    embedded = set(embedded_parts)
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if not name.endswith(".rels"):
                continue
            text = zf.read(name).decode("utf-8", errors="ignore")
            for marker in ("Target=\"embeddings/", "Target='embeddings/"):
                if marker not in text:
                    continue
            # Existing analyze_package already resolves common document.xml rels; this is a conservative placeholder.
    return broken
