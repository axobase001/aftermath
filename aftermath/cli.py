from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.converters import latex_to_mathml, latex_to_omml
from aftermath.docx import inspect_docx, patch_docx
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
    patch.add_argument("--report", help="Report JSON path. Defaults to <out>.report.json.")
    patch.add_argument("--strict", action="store_true", help="Return a non-zero exit code if any formula fails.")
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
    )
    print(json.dumps({
        "output": report.get("output_path"),
        "report": str(report_path),
        "total_latex_blocks": report["total_latex_blocks"],
        "converted_count": report["converted_count"],
        "failed_count": report["failed_count"],
        "patch_action": report.get("patch_action"),
        "message": report.get("message"),
    }, ensure_ascii=False))
    if args.strict and report["failed_count"]:
        return 1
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
