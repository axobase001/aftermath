# Report Schema

AfterMath writes JSON and Markdown reports for `patch` and `inspect`.

## Top-Level Fields

- `input_path`: Input DOCX path.
- `output_path`: Output DOCX path for `patch`; `null` for inspect-only reports.
- `total_latex_blocks`: Number of LaTeX placeholders detected.
- `converted_count`: Number of formulas converted to OMML.
- `failed_count`: Number of formulas that failed conversion.
- `fallback_count`: Number of formulas emitted as fallback output. v0.1.0 keeps failed source text by default, so this is normally `0`.
- `detected_omml_count_before`: Number of OMML equations already present before patching.
- `detected_ole_or_mathtype_like_count`: Number of OLE or MathType-like objects detected.
- `per_formula_records`: One record per detected LaTeX placeholder.

Compatibility aliases may also appear in v0.1.0 reports: `input`, `output`, `latex_blocks`, `converted`, `failed`, `fallback`, `omml_equations`, and `ole_objects`.

## `per_formula_records`

Each formula record contains:

- `index`: One-based formula index in detection order.
- `delimiter_type`: Placeholder type, such as `double-dollar`, `bracket`, or `eq-tag`.
- `source_latex`: Source LaTeX extracted from the DOCX.
- `status`: `converted`, `failed`, or `fallback`.
- `error_message`: Error detail when conversion fails; otherwise `null`.
- `paragraph_index`: Zero-based paragraph index where the placeholder was detected.
- `output_type`: `omml`, `fallback`, or `kept_source`.

Compatibility aliases may also appear: `marker`, `latex`, and `error`.

## Safety Meaning

If a formula fails and `output_type` is `kept_source`, the original placeholder text was preserved in the output DOCX and the failure was recorded for the user.
