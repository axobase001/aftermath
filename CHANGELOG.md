# Changelog

All notable changes to AfterMath are documented here.

## v0.4.3 - 2026-05-07

Surgical range-safe replacement for MathType UI clipboard conversion.

### Added

- `aftermath mathtype repair-output` repairs preserved OMML equations in a partial UI-bridge output without rerunning the whole document.
- Repair source mapping reads the previous semantic conversion report and maps original equation indexes to remaining OMath indexes in the partial DOCX.
- Range-safe replacement now records per-equation strategy attempts:
  - `v0.4.2_default`
  - `delete_first_anchor_insert`
  - `temp_doc_copy_paste`
  - `paragraph_local_rebuild`
  - `preserved`
- `semantic-convert-doc --engine ui-clipboard` now falls through the same strategy chain before preserving a failed equation.
- Added tests for repair-output selection, report writing, failure preservation, and strategy availability.

### Fixed

- Fixed cases where deleting the original OMML range could swallow the inserted MathType object.
- Fixed PowerShell strategy return handling so failed fallback attempts cannot be misreported as successful conversions.

### Safety

- The original document is never overwritten.
- A formula is reported as converted only after a replacement strategy actually succeeds.
- If every strategy fails, the original OMML is preserved and the report records each failed attempt.
- No MathType private binary parsing.
- No fake MathType OLE generation.
- No blank OLE success.

### Local Validation

- Partial repair input: `OMaths=2`, `mathtype_like_count=71`, `object_nonempty_count=71`.
- `repair-output --equations 46,51`: converted both remaining equations.
- Repaired output: `OMaths=0`, `InlineShapes=81`, `Paragraphs=658`, `mathtype_like_count=73`, `object_nonempty_count=73`, `suspicious_empty_ole_count=0`.
- Full rerun from original document:
  - extracted: 63
  - reconstructed: 63
  - converted_to_mathtype: 63
  - preserved_failed: 0
  - failed: 0
  - strategies: 61 via `v0.4.2_default`, 2 via `temp_doc_copy_paste`
  - verify: Word opens, `OMaths=0`, `InlineShapes=81`, `Paragraphs=658`, `mathtype_like_count=73`, `object_nonempty_count=73`, `suspicious_empty_ole_count=0`.

## v0.4.2 - 2026-05-07

MathType UI / clipboard source import bridge.

### Added

- `aftermath mathtype ui-probe` opens a temporary MathType OLE editor and enumerates menus, controls, and candidate source-import actions.
- `aftermath mathtype clipboard-probe` tests public source payloads such as plain LaTeX, TeX delimiters, plain MathML, HTML MathML, and RTF text.
- `aftermath mathtype generate-one-ui` gates MathType object generation through verified UI / clipboard automation.
- `aftermath mathtype verify-output` checks that output DOCX files open in Word and contain non-empty MathType / OLE-like objects.
- `semantic-convert-doc --engine ui-clipboard` can replace OMML equations only after `generate-one-ui` succeeds.
- Added `aftermath/adapters/mathtype_ui/` for window probing, clipboard payload construction, editor driving, Word OLE insertion, and output verification.
- Added tests for UI probe parsing, clipboard payload construction, generate-one gate behavior, semantic conversion gating, and empty-OLE verification.

### Safety

- A blank `Equation.DSMT4` object is never treated as a successful conversion.
- Full document conversion is blocked until `generate-one-ui` proves a non-empty MathType object can be created from public source.
- During document replacement, the original OMML is deleted only after the new MathType object is inserted and verified at the range level.
- If deletion would remove the inserted object, AfterMath undoes the step, preserves the original OMML, and reports the equation as failed.
- No MathType private binary parsing.
- No fake MathType OLE generation.
- No bundled MathType runtime.

### Local Validation

- `ui-probe`: MathType editor window found; import, clipboard, update, and close-return actions detected.
- `clipboard-probe` with `\frac{a}{b}`: `plain_latex` produced a verified non-empty MathType OLE object.
- `generate-one-ui` with `\frac{a}{b}`: Word opens, `OMaths=0`, `mathtype_like_count=1`, `object_nonempty_count=1`, `suspicious_empty_ole_count=0`.
- Real document staged runs:
  - `--max-equations 1`: valid output, `OMaths=62`, `mathtype_like_count=11`.
  - `--max-equations 3`: valid output, `OMaths=60`, `mathtype_like_count=13`.
  - `--max-equations 10`: valid output, `OMaths=53`, `mathtype_like_count=20`.
  - Full run: valid partial output, `OMaths=2`, `mathtype_like_count=71`, `object_nonempty_count=71`, `suspicious_empty_ole_count=0`.
- Two difficult formulas were preserved as OMML instead of being silently lost.

## v0.4.1 - 2026-05-07

Semantic reverse reconstruction and MathType validation gates.

### Added

- `aftermath reverse extract-omml` extracts Word native OMML equations from DOCX files.
- `aftermath reverse omml-to-ir` reconstructs EquationIR records and renders normalized LaTeX plus Presentation MathML.
- Added `aftermath/equation_ir/` with OMML reader, canonical hashes, MathML rendering, LaTeX rendering, and structural comparison helpers.
- `aftermath mathtype validate-source` and `validate-batch` report whether generated MathML / LaTeX can be accepted by a confirmed MathType route.
- `aftermath mathtype generate-one` is a gated source-to-MathType-object command.
- `aftermath mathtype semantic-convert-doc` performs extraction, reconstruction, validation, and safe document-level reporting.
- Added `docs/semantic_reverse_reconstruction.md`.
- Added tests for OMML -> IR -> MathML, validation failure behavior, dry-run safety, `--max-equations`, and report generation.

### Safety

- `semantic-convert-doc --dry-run` never creates an output DOCX.
- Failed validation preserves original OMML.
- Full replacement is blocked until `generate-one` proves a real MathType object can be generated from MathML or LaTeX.
- The adapter distinguishes blank OLE creation from source import. A blank `Equation.DSMT4` object is not treated as a successful formula conversion.

### Local Validation

- Real document OMML extraction: 63 equations.
- Real document semantic reconstruction: 63 reconstructed, 0 failed.
- MathType validation gate: unavailable on the current machine because no official MathML / LaTeX source import route is confirmed.
- Test suite: 49 tests passing.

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
