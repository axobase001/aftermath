# Changelog

All notable changes to AfterMath are documented here.

## v0.1.0 - 2026-05-07

Initial public release candidate for the narrow DOCX-to-OMML workflow.

### Added

- LaTeX placeholders inside `.docx` files can be converted to editable Word OMML equations.
- `aftermath patch` patches `$$...$$`, `\[...\]`, and `{{eq: ...}}` placeholders in DOCX documents.
- `aftermath inspect` scans DOCX files and reports LaTeX placeholders, existing OMML, and OLE / MathType-like objects.
- `aftermath convert` converts one LaTeX formula to OMML or MathML.
- JSON and Markdown reports for patch and inspect runs.
- `--strict` mode returns a non-zero exit code if any equation fails.
- Failed equations are preserved as source text by default and recorded in the report.
- Equation-number paragraphs and common inline numbering patterns are preserved.
- Windows fallback launchers are included for environments where Python script directories are not on `PATH`.

### Validation

- Demo document: `examples/demo_20_formulas.docx`
- Demo patch result: `converted_count=20`, `failed_count=0`
- End-to-end test suite: 14 tests passing
- Microsoft Word COM validation on Windows: `OMaths=20`, `InlineShapes=0`

### Safety

- No VBA macros.
- No OLE equation generation.
- No MathType private format parsing.
- No proprietary equation objects.
