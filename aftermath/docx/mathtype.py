from __future__ import annotations

import csv
import json
import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.converters.latex_to_omml import latex_to_omml, omml_to_paragraph
from aftermath.errors import ConversionError, DocxPatchError
from .patcher import write_docx_preserving_package
from .reader import (
    NS,
    REL_NS,
    R_NS,
    analyze_package,
    count_omml,
    direct_body_paragraphs,
    is_mathtype_like,
    local_name,
    read_document_xml,
    try_word_com_counts,
)

ET.register_namespace("w", NS["w"])
ET.register_namespace("m", NS["m"])
ET.register_namespace("o", NS["o"])
ET.register_namespace("r", NS["r"])
ET.register_namespace("v", NS["v"])


def build_mathtype_inventory(input_path: str | Path, with_word_com: bool = False) -> dict:
    input_path = Path(input_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")

    tree, document_xml = read_document_xml(input_path)
    root = tree.getroot()
    relationships = load_relationships(input_path)
    objects = collect_ole_objects(root, relationships)
    analysis = analyze_package(input_path, root=root, document_xml=document_xml)

    preview_image_count = sum(1 for item in objects if item.get("preview_image_path"))
    recoverable_source_count = sum(1 for item in objects if item.get("has_public_source"))
    private_count = sum(1 for item in objects if item.get("embedded_part_path") and not item.get("has_public_source"))

    inventory = {
        "input_path": str(input_path),
        "total_omml_count": count_omml(root),
        "inline_shape_count": None,
        "ole_object_count": analysis["ole_object_count"],
        "mathtype_like_count": analysis["mathtype_like_count"],
        "embedded_binary_parts": analysis["embedded_binary_parts"],
        "embedded_binary_part_count": analysis["embedded_binary_part_count"],
        "preview_image_count": preview_image_count,
        "recoverable_source_count": recoverable_source_count,
        "nonrecoverable_private_ole_count": private_count,
        "patch_safety_level": "no_rewrite_recommended" if analysis["has_ole"] else "safe",
        "has_ole": analysis["has_ole"],
        "has_mathtype_like": analysis["has_mathtype_like"],
        "objects": objects,
    }
    if with_word_com:
        counts = try_word_com_counts(input_path)
        inventory.update(counts)
        inventory["inline_shape_count"] = counts.get("inline_shapes_count")
    return inventory


def collect_ole_objects(root: ET.Element, relationships: dict[str, str]) -> list[dict]:
    records: list[dict] = []
    for paragraph_index, paragraph in enumerate(direct_body_paragraphs(root), start=1):
        for obj in paragraph.findall(".//w:object", NS):
            ole = obj.find(".//o:OLEObject", NS)
            if ole is None:
                continue
            object_index = len(records) + 1
            attrs = {local_name(key): value for key, value in ole.attrib.items()}
            relationship_id = attrs.get("id")
            embedded_part = relationships.get(relationship_id or "")

            preview_part = None
            image = obj.find(".//v:imagedata", NS)
            if image is not None:
                image_rid = image.attrib.get(f"{{{R_NS}}}id") or image.attrib.get("id")
                preview_part = relationships.get(image_rid or "")

            alt_text = find_alt_text(paragraph)
            source_type = public_source_type(alt_text)
            has_public_source = source_type is not None
            has_preview = preview_part is not None
            has_private_ole = embedded_part is not None
            recoverability = recoverability_label(has_public_source, source_type, has_preview, has_private_ole)
            recommended_action = recommended_action_for(recoverability)
            class_type = attrs.get("ClassType") or attrs.get("ProgID") or attrs.get("ProgId")
            prog_id = attrs.get("ProgID") or attrs.get("ProgId")

            records.append({
                "object_index": object_index,
                "paragraph_index": paragraph_index,
                "class_type": class_type,
                "prog_id": prog_id,
                "relationship_id": relationship_id,
                "embedded_part_path": embedded_part,
                "preview_image_path": preview_part,
                "has_alt_text": bool(alt_text),
                "alt_text": alt_text,
                "has_public_source": has_public_source,
                "source_type": source_type,
                "recoverability": recoverability,
                "recommended_action": recommended_action,
                "mathtype_like": is_mathtype_like(" ".join(str(value) for value in attrs.values())),
            })
    return records


def extract_preview_images(input_path: str | Path, out_dir: str | Path) -> dict:
    input_path = Path(input_path)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    inventory = build_mathtype_inventory(input_path)
    extracted = []
    with zipfile.ZipFile(input_path, "r") as zf:
        for item in inventory["objects"]:
            preview_part = item.get("preview_image_path")
            if not preview_part or preview_part not in zf.namelist():
                continue
            suffix = Path(preview_part).suffix or ".bin"
            output_name = f"equation_{item['object_index']:03d}{suffix}"
            output_path = out_dir / output_name
            output_path.write_bytes(zf.read(preview_part))
            item["extracted_preview_path"] = str(output_path)
            item["preview_is_editable_equation"] = False
            extracted.append(str(output_path))
    inventory["extracted_preview_count"] = len(extracted)
    inventory["extracted_preview_files"] = extracted
    write_inventory_outputs(inventory, out_dir / "inventory.json")
    return inventory


def migrate_mathtype(
    input_path: str | Path,
    output_path: str | Path,
    to: str = "omml",
    mapping_path: str | Path | None = None,
    report_path: str | Path | None = None,
) -> dict:
    if to != "omml":
        raise DocxPatchError(f"unsupported migration target: {to}")
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise DocxPatchError("output path must be different from input path")

    mapping = load_mapping(mapping_path)
    tree, _document_xml = read_document_xml(input_path)
    root = tree.getroot()
    body = root.find("w:body", NS)
    if body is None:
        raise DocxPatchError("word/document.xml has no body")

    inventory = build_mathtype_inventory(input_path)
    records = []
    object_index = 0
    migrated_count = 0
    failed_count = 0
    children = list(body)
    for paragraph in list(children):
        objects = paragraph.findall(".//w:object", NS)
        if not objects:
            continue
        for _obj in objects:
            object_index += 1
            latex = mapping.get(object_index)
            if not latex:
                records.append(migration_record(object_index, "preserved", "private OLE binary; no public equation source found"))
                continue
            try:
                omath = latex_to_omml(latex)
            except ConversionError as exc:
                failed_count += 1
                records.append(migration_record(object_index, "failed", str(exc), latex))
                continue
            ppr = paragraph.find("w:pPr", NS)
            replacement = omml_to_paragraph(omath, ppr)
            replace_paragraph(body, paragraph, replacement)
            migrated_count += 1
            records.append(migration_record(object_index, "migrated", None, latex))
            break

    output_path.parent.mkdir(parents=True, exist_ok=True)
    if migrated_count:
        document_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        write_docx_preserving_package(input_path, output_path, document_xml)
        patch_action = "migrated_public_source_to_omml"
    else:
        shutil.copyfile(input_path, output_path)
        patch_action = "copied_no_migrations"

    report = {
        "input_path": str(input_path),
        "output_path": str(output_path),
        "target": to,
        "mapping_path": str(mapping_path) if mapping_path else None,
        "object_count": len(inventory["objects"]),
        "migrated_count": migrated_count,
        "preserved_count": sum(1 for item in records if item["status"] == "preserved"),
        "failed_count": failed_count,
        "patch_action": patch_action,
        "objects": records,
        "inventory": inventory,
    }
    if report_path:
        write_json(Path(report_path), report)
        write_markdown(Path(report_path).with_suffix(".md"), migration_markdown(report))
    return report


def write_inventory_outputs(inventory: dict, report_path: str | Path) -> None:
    report_path = Path(report_path)
    report_path.parent.mkdir(parents=True, exist_ok=True)
    if report_path.suffix.lower() == ".md":
        write_markdown(report_path, inventory_markdown(inventory))
        write_json(report_path.with_suffix(".json"), inventory)
    else:
        write_json(report_path, inventory)
        write_markdown(report_path.with_suffix(".md"), inventory_markdown(inventory))


def load_relationships(docx_path: Path) -> dict[str, str]:
    rels: dict[str, str] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        rel_name = "word/_rels/document.xml.rels"
        if rel_name not in zf.namelist():
            return rels
        root = ET.fromstring(zf.read(rel_name))
        for rel in root.findall(f".//{{{REL_NS}}}Relationship"):
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if not rid:
                continue
            if target.startswith("/"):
                part = target.lstrip("/")
            else:
                part = str(Path("word") / target).replace("\\", "/")
            rels[rid] = part
    return rels


def load_mapping(mapping_path: str | Path | None) -> dict[int, str]:
    if not mapping_path:
        return {}
    path = Path(mapping_path)
    rows: dict[int, str] = {}
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        if "object_index" not in (reader.fieldnames or []) or "latex" not in (reader.fieldnames or []):
            raise DocxPatchError("mapping CSV must contain object_index and latex columns")
        for row in reader:
            rows[int(row["object_index"])] = row["latex"]
    return rows


def find_alt_text(paragraph: ET.Element) -> str:
    texts: list[str] = []
    for elem in paragraph.iter():
        for key, value in elem.attrib.items():
            if local_name(key) in {"descr", "title", "alt", "name"} and value:
                texts.append(value)
    return " ".join(texts).strip()


def public_source_type(alt_text: str) -> str | None:
    text = alt_text.strip().lower()
    if text.startswith("latex:") or text.startswith("tex:"):
        return "latex_available"
    if text.startswith("mathml:") or "<math" in text:
        return "mathml_available"
    if text.startswith("omml:"):
        return "omml_available"
    return None


def recoverability_label(has_public_source: bool, source_type: str | None, has_preview: bool, has_private_ole: bool) -> str:
    if has_public_source and source_type:
        return source_type
    if has_preview:
        return "preview_only"
    if has_private_ole:
        return "private_ole_only"
    return "unknown"


def recommended_action_for(recoverability: str) -> str:
    if recoverability in {"latex_available", "mathml_available", "omml_available"}:
        return "migrate_to_omml"
    if recoverability == "preview_only":
        return "export_preview_for_manual_review"
    if recoverability == "private_ole_only":
        return "preserve"
    return "requires_official_mathtype_adapter"


def migration_record(object_index: int, status: str, error: str | None, latex: str | None = None) -> dict:
    return {
        "object_index": object_index,
        "status": status,
        "source_latex": latex,
        "error_message": error,
        "output_type": "omml" if status == "migrated" else "preserved_ole",
    }


def replace_paragraph(body: ET.Element, old: ET.Element, new: ET.Element) -> None:
    children = list(body)
    index = children.index(old)
    body.remove(old)
    body.insert(index, new)


def inventory_markdown(inventory: dict) -> str:
    lines = [
        "# AfterMath MathType Inventory",
        "",
        f"- Input: `{inventory.get('input_path')}`",
        f"- OMML equations: {inventory.get('total_omml_count')}",
        f"- InlineShapes: {inventory.get('inline_shape_count')}",
        f"- OLE objects: {inventory.get('ole_object_count')}",
        f"- MathType-like objects: {inventory.get('mathtype_like_count')}",
        f"- Embedded binary parts: {inventory.get('embedded_binary_part_count')}",
        f"- Preview images: {inventory.get('preview_image_count')}",
        f"- Recoverable sources: {inventory.get('recoverable_source_count')}",
        f"- Private OLE only: {inventory.get('nonrecoverable_private_ole_count')}",
        f"- Patch safety level: {inventory.get('patch_safety_level')}",
        "",
        "## Objects",
        "",
    ]
    for item in inventory.get("objects", []):
        lines.append(
            f"- #{item['object_index']} paragraph {item['paragraph_index']}: "
            f"{item.get('prog_id') or item.get('class_type') or 'OLE object'}; "
            f"recoverability={item.get('recoverability')}; action={item.get('recommended_action')}"
        )
        if item.get("embedded_part_path"):
            lines.append(f"  Embedded: `{item['embedded_part_path']}`")
        if item.get("preview_image_path"):
            lines.append(f"  Preview: `{item['preview_image_path']}`")
    return "\n".join(lines) + "\n"


def migration_markdown(report: dict) -> str:
    lines = [
        "# AfterMath MathType Migration Report",
        "",
        f"- Input: `{report.get('input_path')}`",
        f"- Output: `{report.get('output_path')}`",
        f"- Target: {report.get('target')}",
        f"- Migrated: {report.get('migrated_count')}",
        f"- Preserved: {report.get('preserved_count')}",
        f"- Failed: {report.get('failed_count')}",
        "",
    ]
    for item in report.get("objects", []):
        lines.append(f"- #{item['object_index']} {item['status']}: {item.get('error_message') or ''}")
    return "\n".join(lines) + "\n"


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def write_markdown(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")

