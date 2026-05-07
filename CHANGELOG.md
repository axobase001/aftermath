# Changelog

All notable changes to AfterMath are documented here.

## v0.4.0 - 2026-05-07

Official MathType adapter probe and safe conversion gate.

### Added

- `aftermath mathtype probe` for local Word / MathType capability reports.
- `aftermath mathtype convert-doc` for gated official MathType document conversion attempts.
- `aftermath mathtype convert-one` for gated single-equation official adapter attempts.
- `aftermath patch --target mathtype-official` routes through the official adapter gate.
- Minimal `OMML -> MathML` converter coverage for fractions, scripts, radicals, matrices, delimiters, accents, and text operators.
- `docs/mathtype_official_adapter.md` documenting the Windows-only official adapter rules.
- Unit tests for probe failure behavior, safe failed conversion, report generation, no-overwrite protection, and OMML to MathML conversion.

### Safety

- If no non-interactive official Word / MathType route is confirmed, AfterMath creates no output DOCX and reports `engine=unavailable`.
- Input documents are never overwritten.
- Registered `Equation.DSMT4` classes and visible MathType ribbon callbacks are not treated as sufficient proof of batch conversion capability.
- No MathType private binary parsing.
- No fake `Equation.DSMT4` OLE generation.
- No bundled MathType runtime.
- No VBA macro injection.

### Validation

- Local probe can detect Word COM, installed MathType files, registered OLE class names, and MathType Word add-in evidence.
- Test suite: 36 tests passing.

## v0.3.0 - 2026-05-07

MathType compatibility layers and source-mapped OMML generation.

### Added

- `aftermath inspect-mathtype` for MathType / OLE-aware inventory reports.
- `aftermath inventory` for human-readable equation inventories.
- `aftermath extract-preview` for preview image extraction.
- `aftermath migrate-mathtype --to omml` for best-effort migration.
- `aftermath patch --preserve-ole` as an explicit compatibility flag.
- Mapping-file migration with `object_index,latex` CSV files.
- `aftermath patch --target mathtype-compatible` generates editable OMML plus AfterMath source metadata.
- Added `word/customXml/aftermath_equations.xml` source maps for generated equations.
- Added `aftermath extract-source` to recover source LaTeX from AfterMath source maps.
- Added `aftermath roundtrip` to export recovered LaTeX as Markdown blocks.
- Added official adapter design documentation only; no official MathType adapter is implemented in v0.3.0.
- Added synthetic DOCX fixtures under `tests/fixtures/`.
- Added source-map tests proving generated equations remain OMML and do not create OLE objects.

### Safety

- Private MathType / OLE binary objects are preserved when no public equation source exists.
- Migration reports explicitly say `private OLE binary; no public equation source found`.
- `mathtype-compatible` is not MathType OLE. It is OMML plus traceable open metadata.
- Preview generation remains optional and must never be labeled as editable output.
- Existing embeddings, relationships, media, and unknown package parts are preserved.
- No MathType private binary parsing.
- No fake proprietary OLE generation.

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
