# Limitations

AfterMath is a small compatibility layer, not a full MathType replacement.

## Not Supported

- Full LaTeX macro package compatibility.
- MathType private format parsing.
- Fake MathType OLE generation or proprietary OLE construction.
- Guaranteed OMML to MathType conversion.
- Proprietary object cloning.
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
- OLE-safe no-op behavior for documents that contain no LaTeX placeholders.
- Byte-for-byte no-op copying with `--copy-if-noop`.
- MathType / OLE inventory reports.
- Preview image extraction for manual review.
- Best-effort OLE migration only through public source or user mapping.
- Open `mathtype-compatible` generation through OMML plus source metadata.
- Optional local Word + MathType UI / clipboard source import, gated by non-empty output verification.

## Conversion Philosophy

Unsupported LaTeX must fail visibly. AfterMath should record the error and preserve the source formula rather than emitting broken XML or pretending the formula was converted.
