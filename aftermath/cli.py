from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.adapters.mathtype_official import (
    convert_doc as mathtype_convert_doc,
    convert_one as mathtype_convert_one,
    probe_mathtype,
)
from aftermath.adapters.mathtype_validation import validate_batch as mathtype_validate_batch
from aftermath.adapters.mathtype_validation import validate_source as mathtype_validate_source
from aftermath.adapters.mathtype_ui import clipboard_probe as mathtype_clipboard_probe
from aftermath.adapters.mathtype_ui import generate_one_ui as mathtype_generate_one_ui
from aftermath.adapters.mathtype_ui import repair_output_ui as mathtype_repair_output_ui
from aftermath.adapters.mathtype_ui import ui_probe as mathtype_ui_probe
from aftermath.adapters.mathtype_ui import verify_output as mathtype_verify_output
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
from aftermath.reverse import write_reverse_ir
from aftermath.semantic_convert import generate_one as semantic_generate_one
from aftermath.semantic_convert import semantic_convert_doc
from aftermath.word import write_omml_inventory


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
        if args.command == "reverse":
            return cmd_reverse(args)
        if args.command == "mathtype":
            return cmd_mathtype(args)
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
    patch.add_argument("--target", default="omml", choices=["omml", "mathtype-compatible", "mathtype-official"])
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

    reverse = sub.add_parser("reverse", help="Reverse Word OMML equations into AfterMath semantic records.")
    reverse_sub = reverse.add_subparsers(dest="reverse_command")

    extract_omml = reverse_sub.add_parser("extract-omml", help="Extract Word OMML equations from a DOCX.")
    extract_omml.add_argument("input", help="Input .docx path.")
    extract_omml.add_argument("--out", required=True, help="Output omml_inventory.json path.")
    extract_omml.add_argument("--no-word-com", action="store_true", help="Skip optional Word COM range extraction.")

    omml_to_ir = reverse_sub.add_parser("omml-to-ir", help="Extract OMML and reconstruct EquationIR.")
    omml_to_ir.add_argument("input", help="Input .docx path.")
    omml_to_ir.add_argument("--out", required=True, help="Output equations_ir.json path.")
    omml_to_ir.add_argument("--no-word-com", action="store_true", help="Skip optional Word COM range extraction.")

    mt = sub.add_parser("mathtype", help="Optional official MathType adapter commands.")
    mt_sub = mt.add_subparsers(dest="mathtype_command")

    mt_probe = mt_sub.add_parser("probe", help="Probe Word / MathType official adapter capability.")
    mt_probe.add_argument("--report", help="Optional capability report JSON path.")

    mt_convert_doc = mt_sub.add_parser("convert-doc", help="Convert a DOCX through an official MathType adapter when available.")
    mt_convert_doc.add_argument("input", help="Input .docx path.")
    mt_convert_doc.add_argument("--out", required=True, help="Output .docx path.")
    mt_convert_doc.add_argument("--engine", default="auto", choices=["auto", "word-addin-bulk", "ole-per-equation"])
    mt_convert_doc.add_argument("--report", help="Report JSON path. Defaults to <out>.mathtype-report.json.")

    mt_convert_one = mt_sub.add_parser("convert-one", help="Convert one formula through an official MathType adapter when available.")
    source = mt_convert_one.add_mutually_exclusive_group(required=True)
    source.add_argument("--latex", help="LaTeX source.")
    source.add_argument("--mathml", help="MathML XML path.")
    mt_convert_one.add_argument("--out", required=True, help="Output .docx path.")
    mt_convert_one.add_argument("--report", help="Report JSON path. Defaults to <out>.mathtype-report.json.")

    mt_validate_source = mt_sub.add_parser("validate-source", help="Validate a LaTeX or MathML source through MathType when available.")
    validation_source = mt_validate_source.add_mutually_exclusive_group(required=True)
    validation_source.add_argument("--latex", help="LaTeX source.")
    validation_source.add_argument("--mathml", help="MathML XML path.")
    mt_validate_source.add_argument("--report", help="Validation report JSON path.")

    mt_validate_batch = mt_sub.add_parser("validate-batch", help="Validate an equations_ir.json batch.")
    mt_validate_batch.add_argument("input", help="Input equations_ir.json path.")
    mt_validate_batch.add_argument("--out", required=True, help="Output validation_report.json path.")

    mt_ui_probe = mt_sub.add_parser("ui-probe", help="Open a temporary MathType OLE editor and enumerate UI surfaces.")
    mt_ui_probe.add_argument("--out", required=True, help="Output ui_probe.report.json path.")

    mt_clipboard_probe = mt_sub.add_parser("clipboard-probe", help="Probe MathType source import through clipboard payloads.")
    clip_source = mt_clipboard_probe.add_mutually_exclusive_group(required=True)
    clip_source.add_argument("--latex", help="LaTeX source.")
    clip_source.add_argument("--mathml", help="MathML XML path.")
    mt_clipboard_probe.add_argument("--out", required=True, help="Output clipboard probe report JSON path.")

    mt_generate_one = mt_sub.add_parser("generate-one", help="Generate one MathType object through an official route when available.")
    generate_source = mt_generate_one.add_mutually_exclusive_group(required=True)
    generate_source.add_argument("--latex", help="LaTeX source.")
    generate_source.add_argument("--mathml", help="MathML XML path.")
    mt_generate_one.add_argument("--out", required=True, help="Output .docx path.")
    mt_generate_one.add_argument("--report", help="Report JSON path. Defaults to <out>.mathtype-report.json.")

    mt_generate_one_ui = mt_sub.add_parser("generate-one-ui", help="Generate one MathType object through UI / clipboard automation.")
    generate_ui_source = mt_generate_one_ui.add_mutually_exclusive_group(required=True)
    generate_ui_source.add_argument("--latex", help="LaTeX source.")
    generate_ui_source.add_argument("--mathml", help="MathML XML path.")
    generate_ui_source.add_argument("--source", help="Source JSON containing latex/source_latex or mathml.")
    mt_generate_one_ui.add_argument("--out", required=True, help="Output .docx path.")
    mt_generate_one_ui.add_argument("--report", help="Report JSON path. Defaults to <out>.ui-report.json.")

    mt_verify = mt_sub.add_parser("verify-output", help="Verify MathType / OLE output DOCX safety.")
    mt_verify.add_argument("input", help="Output .docx path to verify.")
    mt_verify.add_argument("--report", required=True, help="Verification report JSON path.")

    mt_repair = mt_sub.add_parser("repair-output", help="Surgically repair preserved OMML equations in a partial UI-bridge output.")
    mt_repair.add_argument("input", help="Partial output .docx path.")
    mt_repair.add_argument("--out", required=True, help="Repaired output .docx path.")
    mt_repair.add_argument("--equations", help="Comma-separated original equation indexes to repair, for example 46,51.")
    mt_repair.add_argument("--source-report", help="Semantic conversion report JSON containing source LaTeX / MathML.")
    mt_repair.add_argument("--report", help="Repair report JSON path. Defaults to <out>.repair-report.json.")

    mt_semantic = mt_sub.add_parser("semantic-convert-doc", help="Semantic OMML -> MathType conversion with validation gates.")
    mt_semantic.add_argument("input", help="Input .docx path.")
    mt_semantic.add_argument("--out", required=True, help="Output .docx path.")
    mt_semantic.add_argument("--engine", default="auto", choices=["auto", "sdk", "ui-automation", "clipboard", "ui-clipboard", "word-addin"])
    mt_semantic.add_argument("--report", help="Report JSON path. Defaults to <out>.semantic-report.json.")
    mt_semantic.add_argument("--max-equations", type=int, help="Only process the first N OMML equations.")
    mt_semantic.add_argument("--dry-run", action="store_true", help="Extract, reconstruct, and validate without writing a DOCX.")
    mt_semantic.add_argument("--keep-omml-on-failure", action=argparse.BooleanOptionalAction, default=True)
    mt_semantic.add_argument("--delete-invalid-output", action="store_true")
    mt_semantic.add_argument("--validation-required", action=argparse.BooleanOptionalAction, default=True)
    mt_semantic.add_argument("--backup-each-step", type=int)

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
    if args.target == "mathtype-official":
        report = mathtype_convert_doc(args.input, args.out, engine="auto", report_path=report_path)
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "engine": report.get("engine"),
            "status": report.get("status"),
            "converted_count": report.get("converted_count"),
            "failed_count": report.get("failed_count"),
        }, ensure_ascii=False))
        return 0 if report.get("status") in {"success", "partial"} else 1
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


def cmd_reverse(args: argparse.Namespace) -> int:
    if args.reverse_command == "extract-omml":
        payload = write_omml_inventory(args.input, args.out, with_word_com=not args.no_word_com)
        print(json.dumps({
            "output": args.out,
            "total_omml": payload["total_omml"],
        }, ensure_ascii=False))
        return 0
    if args.reverse_command == "omml-to-ir":
        payload = write_reverse_ir(args.input, args.out, with_word_com=not args.no_word_com)
        print(json.dumps({
            "output": args.out,
            "total_omml": payload["total_omml"],
            "reconstructed_count": payload["reconstructed_count"],
            "partial_count": payload["partial_count"],
            "failed_count": payload["failed_count"],
        }, ensure_ascii=False))
        return 0 if payload["failed_count"] == 0 else 1
    print("aftermath reverse: missing subcommand", file=sys.stderr)
    return 2


def cmd_mathtype(args: argparse.Namespace) -> int:
    if args.mathtype_command == "probe":
        report = probe_mathtype()
        if args.report:
            path = Path(args.report)
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps(report, ensure_ascii=False))
        return 0

    if args.mathtype_command == "convert-doc":
        report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".mathtype-report.json")
        report = mathtype_convert_doc(args.input, args.out, engine=args.engine, report_path=report_path)
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "engine": report.get("engine"),
            "status": report.get("status"),
            "converted_count": report.get("converted_count"),
            "failed_count": report.get("failed_count"),
        }, ensure_ascii=False))
        return 0 if report.get("status") in {"success", "partial"} else 1

    if args.mathtype_command == "convert-one":
        report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".mathtype-report.json")
        report = mathtype_convert_one(args.out, latex=args.latex, mathml_path=args.mathml, report_path=report_path)
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "engine": report.get("engine"),
            "status": report.get("status"),
        }, ensure_ascii=False))
        return 0 if report.get("status") == "success" else 1

    if args.mathtype_command == "validate-source":
        report = mathtype_validate_source(latex=args.latex, mathml_path=args.mathml)
        if args.report:
            path = Path(args.report)
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps(report, ensure_ascii=False))
        return 0 if report.get("status") in {"valid", "partial"} else 1

    if args.mathtype_command == "validate-batch":
        report = mathtype_validate_batch(args.input, out_path=args.out)
        print(json.dumps({
            "output": args.out,
            "engine": report.get("engine"),
            "total": report.get("total"),
            "valid_count": report.get("valid_count"),
            "invalid_count": report.get("invalid_count"),
        }, ensure_ascii=False))
        return 0 if report.get("invalid_count") == 0 else 1

    if args.mathtype_command == "ui-probe":
        report = mathtype_ui_probe(out_path=args.out)
        print(json.dumps({
            "output": args.out,
            "mathtype_window_found": report.get("mathtype_window_found"),
            "candidate_import_actions": len(report.get("candidate_import_actions", [])),
            "candidate_clipboard_actions": len(report.get("candidate_clipboard_actions", [])),
            "errors": report.get("errors", []),
        }, ensure_ascii=False))
        return 0 if report.get("mathtype_window_found") else 1

    if args.mathtype_command == "clipboard-probe":
        report = mathtype_clipboard_probe(latex=args.latex, mathml_path=args.mathml, out_path=args.out)
        print(json.dumps({
            "output": args.out,
            "status": report.get("status"),
            "payload_count": report.get("payload_count"),
            "successful_payloads": report.get("successful_payloads", []),
        }, ensure_ascii=False))
        return 0 if report.get("status") == "success" else 1

    if args.mathtype_command == "generate-one":
        report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".mathtype-report.json")
        report = semantic_generate_one(args.out, latex=args.latex, mathml_path=args.mathml, report_path=report_path)
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "engine": report.get("engine"),
            "status": report.get("status"),
        }, ensure_ascii=False))
        return 0 if report.get("status") == "success" else 1

    if args.mathtype_command == "generate-one-ui":
        report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".ui-report.json")
        report = mathtype_generate_one_ui(
            args.out,
            latex=args.latex,
            mathml_path=args.mathml,
            source_path=args.source,
            report_path=report_path,
        )
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "status": report.get("status"),
            "selected_payload": report.get("selected_payload"),
        }, ensure_ascii=False))
        return 0 if report.get("status") == "success" else 1

    if args.mathtype_command == "verify-output":
        report = mathtype_verify_output(args.input, report_path=args.report)
        print(json.dumps({
            "report": args.report,
            "status": report.get("status"),
            "can_open": report.get("can_open"),
            "omaths": report.get("omaths"),
            "mathtype_like_count": report.get("mathtype_like_count"),
            "object_nonempty_count": report.get("object_nonempty_count"),
            "suspicious_empty_ole_count": report.get("suspicious_empty_ole_count"),
        }, ensure_ascii=False))
        return 0 if report.get("status") == "valid" else 1

    if args.mathtype_command == "repair-output":
        report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".repair-report.json")
        requested = parse_equation_indexes(args.equations)
        report = mathtype_repair_output_ui(
            args.input,
            args.out,
            equations=requested,
            report_source=args.source_report,
            report_path=report_path,
        )
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "status": report.get("status"),
            "attempted": report.get("summary", {}).get("attempted"),
            "converted": report.get("summary", {}).get("converted"),
            "preserved": report.get("summary", {}).get("preserved"),
        }, ensure_ascii=False))
        return 0 if report.get("status") in {"success", "partial"} else 1

    if args.mathtype_command == "semantic-convert-doc":
        report_path = Path(args.report) if args.report else Path(args.out).with_suffix(".semantic-report.json")
        report = semantic_convert_doc(
            args.input,
            args.out,
            engine=args.engine,
            report_path=report_path,
            max_equations=args.max_equations,
            dry_run=args.dry_run,
            keep_omml_on_failure=args.keep_omml_on_failure,
            validation_required=args.validation_required,
            delete_invalid_output=args.delete_invalid_output,
            backup_each_step=args.backup_each_step,
        )
        print(json.dumps({
            "output": report.get("output_path"),
            "report": str(report_path),
            "status": report.get("status"),
            "extracted": report.get("summary", {}).get("extracted"),
            "reconstructed": report.get("summary", {}).get("reconstructed"),
            "validated_by_mathtype": report.get("summary", {}).get("validated_by_mathtype"),
            "converted_to_mathtype": report.get("summary", {}).get("converted_to_mathtype"),
        }, ensure_ascii=False))
        return 0 if report.get("status") in {"success", "partial"} else 1

    print("aftermath mathtype: missing subcommand", file=sys.stderr)
    return 2


def parse_equation_indexes(raw: str | None) -> list[int] | None:
    if not raw:
        return None
    values = []
    for part in raw.split(","):
        item = part.strip()
        if item:
            values.append(int(item))
    return values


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
