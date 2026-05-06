# Limitations

AfterMath v0.1.0 is a small compatibility layer, not a full MathType replacement.

## Not Supported

- Full LaTeX macro package compatibility.
- MathType private format parsing.
- OLE equation generation.
- A GUI formula editor.
- A Microsoft Word plugin.
- Complex automatic cross-reference repair.
- A complete thesis formatting system.
- Arbitrary TeX layout behavior.

## Currently Supported

- Batch replacement of LaTeX placeholders in `.docx` files.
- Editable Word OMML output for a practical subset of paper-style equations.
- Placeholder forms: `$$...$$`, `\[...\]`, and `{{eq: ...}}`.
- Failure-preserving patch behavior: unsupported formulas are kept as source by default.
- JSON and Markdown diagnostic reports.
- Detection of existing OMML and OLE / MathType-like objects without modifying them.

## Conversion Philosophy

Unsupported LaTeX must fail visibly. AfterMath should record the error and preserve the source formula rather than emitting broken XML or pretending the formula was converted.
