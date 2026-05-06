from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.converters import latex_to_mathml, latex_to_omml
from aftermath.docx import (
    build_mathtype_inventory,
    extract_preview_images,
    inspect_docx,
    migrate_mathtype,
    patch_docx,
    write_roundtrip_markdown,
    write_source_json,
)
from aftermath.docx.mathtype import write_inventory_outputs
from aftermath.errors import AfterMathError


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "convert":
            return cmd_convert(args)
        if args.command == "patch":
            return cmd_patch(args)
        if args.command == "inspect":
            return cmd_inspect(args)
        if args.command == "inspect-mathtype":
            return cmd_inspect_mathtype(args)
        if args.command == "inventory":
            return cmd_inventory(args)
        if args.command == "extract-preview":
            return cmd_extract_preview(args)
        if args.command == "migrate-mathtype":
            return cmd_migrate_mathtype(args)
        if args.command == "extract-source":
            return cmd_extract_source(args)
        if args.command == "roundtrip":
            return cmd_roundtrip(args)
        parser.print_help()
        return 2
    except AfterMathError as exc:
        print(f"aftermath: error: {exc}", file=sys.stderr)
        return 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="aftermath", description="Patch DOCX equations without MathType.")
    sub = parser.add_subparsers(dest="command")

    convert = sub.add_parser("convert", help="Convert a LaTeX formula to OMML or MathML.")
    convert.add_argument("--latex", required=True, help="LaTeX formula source.")
    convert.add_argument("--to", choices=["omml", "mathml"], default="omml")
    convert.add_argument("--out", required=True, help="Output XML path.")

    patch = sub.add_parser("patch", help="Patch LaTeX placeholders in a DOCX file.")
    patch.add_argument("input", help="Input .docx path.")
    patch.add_argument("--out", required=True, help="Output .docx path.")
    patch.add_argument("--mode", default="latex-delimiters", choices=["latex-delimiters"])
    patch.add_argument("--target", default="omml", choices=["omml", "mathtype-compatible"])
    patch.add_argument("--report", help="Report JSON path. Defaults to <out>.report.json.")
    patch.add_argument("--strict", action="store_true", help="Return a non-zero exit code if any formula fails.")
    patch.add_argument("--preserve-ole", action="store_true", help="Explicitly preserve existing OLE / MathType objects.")
    patch.add_argument(
        "--copy-if-noop",
        action="store_true",
        help="If no placeholders are found, byte-for-byte copy input to --out instead of leaving it unchanged.",
    )
    patch.add_argument(
        "--keep-source-on-failure",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Keep failed formulas in the DOCX source text. Enabled by default.",
    )

    inspect = sub.add_parser("inspect", help="Inspect a DOCX file for equations and placeholders.")
    inspect.add_argument("input", help="Input .docx path.")
    inspect.add_argument("--report", required=True, help="Report JSON path.")
    inspect.add_argument(
        "--with-word-com",
        action="store_true",
        help="On Windows, try to open Word through COM and include OMaths / InlineShapes counts.",
    )

    inspect_mt = sub.add_parser("inspect-mathtype", help="Inspect legacy MathType / OLE objects in a DOCX file.")
    inspect_mt.add_argument("input", help="Input .docx path.")
    inspect_mt.add_argument("--report", required=True, help="Inventory report path (.json or .md).")
    inspect_mt.add_argument("--with-word-com", action="store_true", help="Include optional Word COM counts on Windows.")

    inventory = sub.add_parser("inventory", help="Write a human-readable DOCX equation inventory.")
    inventory.add_argument("input", help="Input .docx path.")
    inventory.add_argument("--report", required=True, help="Inventory report path (.md or .json).")
    inventory.add_argument("--with-word-com", action="store_true", help="Include optional Word COM counts on Windows.")

    preview = sub.add_parser("extract-preview", help="Extract preview images from MathType / OLE objects.")
    preview.add_argument("input", help="Input .docx path.")
    preview.add_argument("--out-dir", required=True, help="Directory for preview images and inventory reports.")

    migrate = sub.add_parser("migrate-mathtype", help="Best-effort MathType / OLE to OMML migration.")
    migrate.add_argument("input", help="Input .docx path.")
    migrate.add_argument("--out", required=True, help="Output .docx path.")
    migrate.add_argument("--to", default="omml", choices=["omml"])
    migrate.add_argument("--mapping", help="CSV file with object_index,latex columns.")
    migrate.add_argument("--report", help="Migration report JSON path. Defaults to <out>.migration.json.")

    extract_source = sub.add_parser("extract-source", help="Extract AfterMath source map LaTeX from a DOCX.")
    extract_source.add_argument("input", help="Input .docx path.")
    extract_source.add_argument("--out", required=True, help="Output equations.json path.")

    roundtrip = sub.add_parser("roundtrip", help="Recover source LaTeX from an AfterMath source map.")
    roundtrip.add_argument("input", help="Input .docx path.")
    roundtrip.add_argument("--out", required=True, help="Output Markdown path.")

    return parser


def cmd_convert(args: argparse.Namespace) -> int:
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    if args.to == "mathml":
        out.write_text(latex_to_mathml(args.latex), encoding="utf-8")
    else:
        out.write_text(ET.tostring(latex_to_omml(args.latex), encoding="unicode"), encoding="utf-8")
    return 0


def cmd_patch(args: argparse.Namespace) -> int:
    report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".report.json")
    report = patch_docx(
        args.input,
        args.out,
        mode=args.mode,
        report_path=report_path,
        keep_source_on_failure=args.keep_source_on_failure,
        copy_if_noop=args.copy_if_noop,
        preserve_ole=args.preserve_ole,
        target=args.target,
    )
    print(json.dumps({
        "output": report.get("output_path"),
        "report": str(report_path),
        "total_latex_blocks": report["total_latex_blocks"],
        "converted_count": report["converted_count"],
        "failed_count": report["failed_count"],
        "patch_action": report.get("patch_action"),
        "target": report.get("target"),
        "message": report.get("message"),
    }, ensure_ascii=False))
    if args.strict and report["failed_count"]:
        return 1
    return 0


def cmd_inspect_mathtype(args: argparse.Namespace) -> int:
    inventory = build_mathtype_inventory(args.input, with_word_com=args.with_word_com)
    write_inventory_outputs(inventory, args.report)
    print(json.dumps({
        "report": args.report,
        "total_omml_count": inventory["total_omml_count"],
        "ole_object_count": inventory["ole_object_count"],
        "mathtype_like_count": inventory["mathtype_like_count"],
        "preview_image_count": inventory["preview_image_count"],
        "patch_safety_level": inventory["patch_safety_level"],
    }, ensure_ascii=False))
    return 0


def cmd_inventory(args: argparse.Namespace) -> int:
    inventory = build_mathtype_inventory(args.input, with_word_com=args.with_word_com)
    write_inventory_outputs(inventory, args.report)
    print(json.dumps({
        "report": args.report,
        "object_count": len(inventory["objects"]),
        "ole_object_count": inventory["ole_object_count"],
        "mathtype_like_count": inventory["mathtype_like_count"],
    }, ensure_ascii=False))
    return 0


def cmd_extract_preview(args: argparse.Namespace) -> int:
    inventory = extract_preview_images(args.input, args.out_dir)
    print(json.dumps({
        "out_dir": args.out_dir,
        "preview_image_count": inventory["preview_image_count"],
        "extracted_preview_count": inventory["extracted_preview_count"],
        "inventory": str(Path(args.out_dir) / "inventory.json"),
    }, ensure_ascii=False))
    return 0


def cmd_migrate_mathtype(args: argparse.Namespace) -> int:
    report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".migration.json")
    report = migrate_mathtype(args.input, args.out, to=args.to, mapping_path=args.mapping, report_path=report_path)
    print(json.dumps({
        "output": args.out,
        "report": str(report_path),
        "migrated_count": report["migrated_count"],
        "preserved_count": report["preserved_count"],
        "failed_count": report["failed_count"],
    }, ensure_ascii=False))
    return 1 if report["failed_count"] else 0


def cmd_extract_source(args: argparse.Namespace) -> int:
    payload = write_source_json(args.input, args.out)
    print(json.dumps({
        "output": args.out,
        "equation_count": payload["equation_count"],
    }, ensure_ascii=False))
    return 0


def cmd_roundtrip(args: argparse.Namespace) -> int:
    payload = write_roundtrip_markdown(args.input, args.out)
    print(json.dumps(payload, ensure_ascii=False))
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    report = inspect_docx(args.input, report_path=args.report, with_word_com=args.with_word_com)
    print(json.dumps({
        "report": args.report,
        "total_latex_blocks": report["total_latex_blocks"],
        "detected_omml_count_before": report["detected_omml_count_before"],
        "detected_ole_or_mathtype_like_count": report["detected_ole_or_mathtype_like_count"],
        "has_ole": report["has_ole"],
        "has_mathtype_like": report["has_mathtype_like"],
        "patch_safety_level": report["patch_safety_level"],
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
