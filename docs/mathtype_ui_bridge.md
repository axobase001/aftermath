# MathType UI / Clipboard Bridge

AfterMath v0.4.2 adds an optional bridge for machines that already have Microsoft Word and MathType installed.

The goal is narrow: let MathType itself import public source such as LaTeX or MathML through its UI / clipboard behavior, then verify that Word received a real non-empty MathType / OLE object.

This is not private binary parsing. It is not fake OLE generation. It does not bundle MathType.

## Commands

Probe the MathType editor surface:

```powershell
aftermath mathtype ui-probe --out ui_probe.report.json
```

Probe clipboard source import:

```powershell
aftermath mathtype clipboard-probe --latex "\frac{a}{b}" --out clipboard_probe.report.json
aftermath mathtype clipboard-probe --mathml formula.xml --out clipboard_probe.report.json
```

Generate one verified MathType object:

```powershell
aftermath mathtype generate-one-ui --latex "\frac{a}{b}" --out test.docx --report test.report.json
```

Verify an output:

```powershell
aftermath mathtype verify-output test.docx --report verify.report.json
```

Apply to a document only after the one-formula gate succeeds:

```powershell
aftermath mathtype semantic-convert-doc input.docx --out output.docx --engine ui-clipboard --max-equations 1
```

## Safety Gate

`generate-one-ui` is the gate. Full document conversion must not run until this command proves that source import creates a non-empty MathType object.

The verifier checks:

- Word can open the output.
- OLE-like object count is non-zero.
- MathType-like object count is non-zero when detectable.
- Embedded OLE binary parts are non-trivial in size.
- Suspicious empty OLE objects are reported.
- Broken embeddings make the output invalid.

## Replacement Rules

During `semantic-convert-doc --engine ui-clipboard`:

1. Insert a new MathType OLE object at the original OMML range.
2. Paste public source into the MathType editor.
3. Ask MathType to update and close back to Word.
4. Delete the original OMML only after insertion is verified.
5. If deletion removes the inserted object, undo the step, preserve the OMML, and report the equation as failed.

The bridge may return partial success. Partial is acceptable only when failed equations are preserved and reported.

## Boundaries

The bridge does not:

- reverse-engineer MathType private binaries
- construct MTEF or `Equation.DSMT4` binary data
- treat previews as editable equations
- treat blank OLE objects as success
- overwrite the input document
- require manual clicking during a run

If no clipboard payload succeeds, the correct outcome is a clear failure report and no full conversion.
