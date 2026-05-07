# MathType Official Adapter

AfterMath can optionally work with a locally installed Microsoft Word + MathType environment, but only through public or official automation paths exposed on the user's own machine.

This adapter is for legacy submission and delivery workflows that explicitly require real MathType equation objects. It is not part of the core AfterMath path, and it is not required for LaTeX placeholder to OMML conversion.

## Safety Rules

- AfterMath does not include MathType.
- AfterMath does not bundle any proprietary runtime.
- AfterMath does not reverse-engineer MathType private binaries.
- AfterMath does not generate fake `Equation.DSMT4` OLE objects.
- AfterMath does not inject VBA macros.
- AfterMath never overwrites the input document.
- If the official route is unavailable, AfterMath fails with a report and leaves the document unchanged.

## Commands

Probe the local capability:

```powershell
aftermath mathtype probe --report examples/output/mathtype_probe.report.json
```

Convert a document only when an official non-interactive engine is available:

```powershell
aftermath mathtype convert-doc input.docx --out output.docx --engine auto
```

Explicit engine selection:

```powershell
aftermath mathtype convert-doc input.docx --out output.docx --engine word-addin-bulk
aftermath mathtype convert-doc input.docx --out output.docx --engine ole-per-equation
```

Patch routing:

```powershell
aftermath patch input.docx --out output.docx --target mathtype-official
```

## Probe Report

`aftermath mathtype probe` reports:

- `word_com_available`
- `word_version`
- `word_build`
- `mathtype_installed`
- `mathtype_install_path`
- `ole_class_available`
- `ole_class_type`
- `word_addin_available`
- `word_addin_convert_command_detected`
- `official_bulk_convert_available`
- `per_equation_ole_insert_available`
- `blank_ole_insert_available`
- `range_selection_ole_insert_available`
- `source_import_available`
- `supported_imports`
- `recommended_engine`
- `notes`
- `errors`

## Engine Selection

`--engine auto` chooses the first confirmed official path:

1. `word_addin_bulk`
2. `ole_per_equation`
3. `unavailable`

If neither official path is confirmed, AfterMath writes a report, creates no output DOCX, and leaves the original document unchanged.

## Current Boundary

Some MathType Word add-ins expose only ribbon or dialog callbacks. A visible ribbon command is not enough for safe batch conversion. AfterMath only treats a route as available when it can be used non-interactively and verified after saving.

If Word can create a blank `Equation.DSMT4` object but no MathML / LaTeX source import route is available, AfterMath still reports `recommended_engine=unavailable`. A blank OLE object is not a valid converted formula.

## Recommended Fallbacks

When the official adapter is unavailable, use:

```powershell
aftermath patch input.docx --out output.docx --target omml
aftermath patch input.docx --out output.docx --target mathtype-compatible
```

These routes generate open Word OMML equations and source metadata. They do not create MathType private objects.

## UI / Clipboard Bridge

AfterMath v0.4.2 adds a separate UI / clipboard bridge for machines where Word and MathType are installed locally:

```powershell
aftermath mathtype ui-probe --out ui_probe.report.json
aftermath mathtype clipboard-probe --latex "\frac{a}{b}" --out clipboard_probe.report.json
aftermath mathtype generate-one-ui --latex "\frac{a}{b}" --out test.docx
```

This bridge automates public application behavior and verifies the saved DOCX. It still does not parse MathType private binaries or construct fake `Equation.DSMT4` data.

See [mathtype_ui_bridge.md](mathtype_ui_bridge.md).
