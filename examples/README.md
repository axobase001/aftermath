# AfterMath Examples

This directory contains small DOCX files used for smoke testing and demos.

## `demo_20_formulas.docx`

`demo_20_formulas.docx` contains 20 LaTeX equation placeholders using common paper-style structures such as fractions, roots, Greek letters, sums, integrals, matrices, accents, cases, and simple aligned equations.

Run the demo:

```powershell
aftermath patch examples/demo_20_formulas.docx --out examples/output/demo_20_formulas.out.docx
```

The output DOCX is written to:

```text
examples/output/demo_20_formulas.out.docx
```

The default reports are written next to it:

```text
examples/output/demo_20_formulas.out.report.json
examples/output/demo_20_formulas.out.report.md
```

You can also choose an explicit report path:

```powershell
aftermath patch examples/demo_20_formulas.docx --out examples/output/demo_20_formulas.out.docx --report examples/output/demo_20_formulas.report.json
```

## Reading The Report

Open the Markdown report first if you want a human-readable summary. It shows how many formulas were detected, converted, failed, or kept as source.

Open the JSON report if you need machine-readable details. Each `per_formula_records` entry includes the delimiter type, source LaTeX, status, error message, paragraph index, and output type.

## Verifying Editable Word Equations

Open the output DOCX in Microsoft Word and click a converted equation. A successful conversion behaves like a native Word equation, not an image.

On Windows with Microsoft Word installed, the automated optional test checks the same property through Word COM:

```powershell
py -m unittest tests.test_e2e_patch.PatchE2ETest.test_word_com_can_open_output_when_available -v
```

The v0.1.0 demo validation result is:

```text
OMaths=20
InlineShapes=0
```
