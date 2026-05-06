# Report Schema

AfterMath writes JSON and Markdown reports for `patch` and `inspect`.

## Top-Level Fields

- `input_path`: Input DOCX path.
- `output_path`: Output DOCX path for `patch`; `null` for inspect-only reports.
- `total_latex_blocks`: Number of LaTeX placeholders detected.
- `converted_count`: Number of formulas converted to OMML.
- `failed_count`: Number of formulas that failed conversion.
- `fallback_count`: Number of formulas emitted as fallback output. v0.1.x keeps failed source text by default, so this is normally `0`.
- `detected_omml_count_before`: Number of OMML equations already present before patching.
- `detected_ole_or_mathtype_like_count`: Number of OLE or MathType-like objects detected.
- `placeholder_counts`: Counts by delimiter type.
- `ole_object_count`: Count of `o:OLEObject` elements in `word/document.xml`.
- `mathtype_like_count`: Count of OLE objects or raw markers that look like MathType / Equation.DSMT objects.
- `embedded_binary_parts`: Paths under `word/embeddings/*`.
- `embedded_binary_part_count`: Number of embedded binary parts.
- `ole_relationship_count`: Count of relationships whose type is `oleObject`.
- `has_ole`: Whether OLE-like package structures are present.
- `has_mathtype_like`: Whether MathType-like markers are present.
- `patch_safety_level`: `safe`, `cautious`, or `no_rewrite_recommended`.
- `patch_action`: Action taken by `patch`, such as `patched_document_xml_only`, `noop_no_write`, `copied_noop`, or `copied_no_changes`.
- `target`: Equation target, such as `omml` or `mathtype-compatible`.
- `source_map_part`: Source map path when `target=mathtype-compatible`.
- `source_map_equation_count`: Number of generated source-map records.
- `message`: Human-readable summary of the action.
- `copied_input`: Whether the output was copied from the input without patching.
- `inline_shapes_count`: Optional Word COM count when `inspect --with-word-com` is used.
- `per_formula_records`: One record per detected LaTeX placeholder.

Compatibility aliases may also appear in v0.1.x reports: `input`, `output`, `latex_blocks`, `converted`, `failed`, `fallback`, `omml_equations`, and `ole_objects`.

## `per_formula_records`

Each formula record contains:

- `index`: One-based formula index in detection order.
- `delimiter_type`: Placeholder type, such as `double-dollar`, `bracket`, or `eq-tag`.
- `source_latex`: Source LaTeX extracted from the DOCX.
- `status`: `converted`, `failed`, or `fallback`.
- `error_message`: Error detail when conversion fails; otherwise `null`.
- `paragraph_index`: One-based paragraph index where the placeholder was detected.
- `output_type`: `omml`, `fallback`, or `kept_source`.

Compatibility aliases may also appear: `marker`, `latex`, and `error`.

## Safety Meaning

If a formula fails and `output_type` is `kept_source`, the original placeholder text was preserved in the output DOCX and the failure was recorded for the user.

If `patch_action` is `noop_no_write`, no placeholders were found and no output DOCX was created. If `patch_action` is `copied_noop`, no placeholders were found and the output is a byte-for-byte copy of the input.
