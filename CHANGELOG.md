# Changelog

All notable changes to AfterMath are documented here.

## v0.1.1 - 2026-05-07

OLE-safe hotfix for legacy DOCX files.

### Fixed

- `aftermath patch` now pre-scans `word/document.xml` for LaTeX placeholders before writing.
- Documents with zero placeholders are not rewritten by default.
- Added `--copy-if-noop` for byte-for-byte copying when users explicitly want an output file for no-op documents.
- DOCX patching now rewrites only `word/document.xml` and preserves all other zip entries, including `word/embeddings/*`, relationships, media, custom XML, settings, themes, and unknown parts.
- OLE / MathType-heavy documents are marked `no_rewrite_recommended` when no placeholders are present.

### Added

- Enhanced OLE / MathType detection in reports:
  - `ole_object_count`
  - `mathtype_like_count`
  - `embedded_binary_parts`
  - `embedded_binary_part_count`
  - `ole_relationship_count`
  - `has_ole`
  - `has_mathtype_like`
  - `patch_safety_level`
- Optional `inspect --with-word-com` probe for Windows Word COM counts.
- Regression tests for OLE package preservation and no-op copy hashing.

### Validation

- Historical MathType/OLE DOCX with zero placeholders is left unchanged by default.
- `--copy-if-noop` output SHA256 equals the input SHA256.
- Historical DOCX Word COM validation: original and copy both open with `OMaths=63`, `InlineShapes=18`.
- Demo document remains `converted_count=20`, `failed_count=0`.
- End-to-end test suite: 18 tests passing.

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
