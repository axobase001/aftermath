# AfterMath

AfterMath converts LaTeX placeholders inside .docx files into editable Word OMML equations — without MathType, OLE objects, VBA macros, or manual clicking.

AfterMath 可以把 .docx 里的 LaTeX 公式占位符批量转换成 Word 原生可编辑公式，不需要 MathType、不生成 OLE、不使用宏，也不需要手动点击。

No macros. No OLE. No proprietary equation objects. No ritual clicking.

不用宏，不生成 OLE，不依赖私有公式对象，不要求用户在 Word 里做巫术操作。

## What It Is

AfterMath is an open-source bridge for escaping legacy equation workflows. It patches `.docx` files in batch by converting supported LaTeX placeholders into native Word OMML equations.

AfterMath v0.3.0 supports MathType-compatible workflows through inspection, preservation, best-effort migration, and open OMML + source-map generation. It does not reverse-engineer MathType private binaries or generate fake proprietary OLE objects.

AfterMath v0.4.1 adds semantic reverse reconstruction: Word OMML equations can be extracted, reconstructed as EquationIR, rendered to MathML / LaTeX, and passed through a MathType validation gate before any replacement is attempted.

AfterMath 可以在用户本机已安装 MathType 和 Microsoft Word 的情况下，作为可选适配器，把 Word 原生 OMML 公式转换成真实 MathType 公式对象，用于某些仍强制要求 MathType 的历史投稿/交付流程。该功能不逆向 MathType 私有二进制，不伪造 OLE 对象，也不打包任何专有软件。若本机没有可自动调用的官方链路，AfterMath 会明确失败并保留原文档。

AfterMath 支持 MathType 兼容工作流，包括检测、保留、预览导出、有限迁移，以及基于 OMML + source map 的开放兼容公式生成。它不逆向 MathType 私有二进制格式，也不伪造专有 OLE 对象。

## What It Is Not

AfterMath is not another MathType clone. It does not include MathType private format parsing, does not generate OLE equation objects, does not run VBA macros, and does not depend on MathType being installed.

## Safety Principle

Never corrupt the DOCX. If a formula cannot be converted safely, AfterMath keeps the original source text by default and records the failure in `report.json` / `report.md`.

If a document contains OLE / MathType objects and no LaTeX placeholders, AfterMath does not rewrite it by default. Use `--copy-if-noop` only when you explicitly want a byte-for-byte output copy.

## Current Capability

- Patch DOCX placeholders: `$$...$$`, `\[...\]`, and `{{eq: ...}}`.
- Convert a practical subset of LaTeX into editable Word OMML.
- Preserve ordinary text, paragraphs, headings, lists, and common equation-number paragraphs.
- Keep failed formulas as source text by default.
- Generate JSON and Markdown diagnostic reports.
- Inspect existing DOCX files for LaTeX placeholders, OMML equations, and OLE / MathType-like objects.
- Detect embedded OLE binary parts and MathType-like `Equation.DSMT*` objects.
- Avoid rewriting no-placeholder documents by default.
- Inventory, preserve, preview-export, and best-effort migrate legacy MathType / OLE objects.
- Generate `mathtype-compatible` outputs based on OMML plus source metadata.
- Provide a minimal `convert` command for one-off LaTeX to OMML / MathML conversion.

## Install

AfterMath v0.4.1 has no runtime dependency beyond Python 3.10+. The optional official MathType adapter requires a local Windows + Microsoft Word + MathType environment and still fails safely when no official automation route is available.

```powershell
cd AfterMath
py -m pip install -e .
aftermath --help
```

Windows fallback launchers are included:

```powershell
.\aftermath.cmd --help
.\aftermath.ps1 --help
```

If Windows Store Python hangs inside `pip` because of a local WMI issue, run:

```powershell
py tools\install_windows_pip_wmi_guard.py
py -m pip install -e .
```

The guard only disables Python's fragile WMI platform probe in user-site startup so `pip` can finish; it is not required on normal Python installations.

## Quick Start

Patch the 20-formula demo:

```powershell
aftermath patch examples/demo_20_formulas.docx --out examples/output/demo_20_formulas.out.docx
```

Expected summary:

```json
{"total_latex_blocks": 20, "converted_count": 20, "failed_count": 0}
```

Open `examples/output/demo_20_formulas.out.docx` in Microsoft Word. The formulas should be native editable Word equations, not images.

## Smoke Test Commands

Run these from the repository root:

```powershell
py -m pip install -e .
aftermath --help
aftermath patch examples/demo_20_formulas.docx --out examples/output/demo_20_formulas.out.docx
aftermath inspect examples/demo_20_formulas.docx --report examples/output/inspect.report.json
py -m unittest discover -s tests -v
```

On the demo document, Microsoft Word COM validation on Windows reported:

```text
OMaths=20
InlineShapes=0
```

## CLI

Convert one formula:

```powershell
aftermath convert --latex "\frac{a}{b}" --to omml --out examples/output/formula.xml
```

Patch a DOCX:

```powershell
aftermath patch input.docx --out output.docx
```

Patch while explicitly preserving legacy OLE objects:

```powershell
aftermath patch input.docx --out output.docx --preserve-ole
```

Generate open MathType-compatible output with source metadata:

```powershell
aftermath patch input.docx --out output.docx --target mathtype-compatible
```

Probe the optional official MathType adapter:

```powershell
aftermath mathtype probe --report examples/output/mathtype_probe.report.json
```

Attempt official MathType conversion only when the probe reports an available engine:

```powershell
aftermath mathtype convert-doc input.docx --out output.docx --engine auto
aftermath patch input.docx --out output.docx --target mathtype-official
```

If no non-interactive official Word / MathType route is available, no output DOCX is created and the report explains why.

If no placeholders are found, `patch` writes a report but does not create `output.docx` by default:

```text
no placeholders found; document left unchanged
```

If you want a byte-for-byte no-op copy:

```powershell
aftermath patch input.docx --out output.docx --copy-if-noop
```

Write reports to an explicit path:

```powershell
aftermath patch input.docx --out output.docx --report report.json
```

Fail the process if any formula fails:

```powershell
aftermath patch input.docx --out output.docx --strict
```

Inspect without patching:

```powershell
aftermath inspect input.docx --report report.json
```

On Windows, include optional Word COM counts:

```powershell
aftermath inspect input.docx --report report.json --with-word-com
```

Inspect MathType / OLE objects:

```powershell
aftermath inspect-mathtype input.docx --report inventory.json
aftermath inventory input.docx --report inventory.md
```

Extract preview images for manual review:

```powershell
aftermath extract-preview input.docx --out-dir extracted/
```

Preview images are evidence for manual review only. They are not editable equations and are never reported as successful editable conversions.

Best-effort migrate only when public source is available:

```powershell
aftermath migrate-mathtype input.docx --out output.docx --to omml --mapping equations.csv
```

Mapping files use `object_index,latex` columns. If an object only contains private OLE binary data and no mapping/public source is available, AfterMath preserves it and reports `private OLE binary; no public equation source found`.

Recover source LaTeX from AfterMath source maps:

```powershell
aftermath extract-source input.docx --out equations.json
aftermath roundtrip input.docx --out recovered_latex.md
```

Reverse Word native OMML into semantic source:

```powershell
aftermath reverse extract-omml input.docx --out omml_inventory.json
aftermath reverse omml-to-ir input.docx --out equations_ir.json
```

Validate reconstructed MathML / LaTeX through the MathType gate:

```powershell
aftermath mathtype validate-source --latex "\frac{a}{b}"
aftermath mathtype validate-batch equations_ir.json --out validation_report.json
```

Run a safe semantic conversion dry-run:

```powershell
aftermath mathtype semantic-convert-doc input.docx --out output.docx --dry-run --report semantic.report.json
```

`semantic-convert-doc` does not replace formulas unless MathType validation and MathType object generation are both confirmed.

## MathType Compatibility

AfterMath supports legacy MathType documents in three layers:

1. Preserve and inspect existing MathType/OLE objects.
2. Generate open, editable, MathType-compatible equation packages based on OMML + source metadata.
3. Optionally use a locally installed official MathType bridge when available.

AfterMath does not reverse-engineer MathType private binary formats or generate fake proprietary OLE objects.

The official MathType adapter probe is implemented and conservative: a detected MathType ribbon command or registered `Equation.DSMT4` class is reported as evidence, but conversion is enabled only when AfterMath can confirm a non-interactive official route. v0.4.1 also distinguishes blank OLE insertion from source import; a blank OLE object is not a converted formula.

AfterMath 的 MathType 兼容不是复刻私有黑盒，而是分三层：一是识别和保留历史 MathType/OLE 对象；二是生成基于 OMML 和源公式信息的开放兼容公式；三是在用户本机合法安装 MathType 且存在官方接口时，作为未来可选桥接生成真实 MathType 对象。v0.3.0 只包含官方桥接的设计文档，尚未实现该适配器。

## Placeholder Forms

AfterMath scans these placeholder styles:

```text
$$
E = mc^2
$$

\[
\frac{a+b}{c}
\]

{{eq: \sum_i x_i}}
```

## Supported LaTeX Subset

The first release covers common paper-style equations:

- superscripts and subscripts
- fractions
- square roots
- sums and integrals
- Greek letters
- matrices
- brackets
- hat, bar, and tilde accents
- simple `align`-style multi-line formulas
- simple `cases` formulas

Unknown or unsupported macros are reported as failures. They are not silently marked as successful.

## Reports

`patch` writes a JSON report and a Markdown report. If `--report` is not provided, reports are created next to the output DOCX:

```text
output.report.json
output.report.md
```

Important JSON fields:

- `input_path`
- `output_path`
- `total_latex_blocks`
- `converted_count`
- `failed_count`
- `fallback_count`
- `detected_omml_count_before`
- `detected_ole_or_mathtype_like_count`
- `ole_object_count`
- `mathtype_like_count`
- `embedded_binary_parts`
- `has_ole`
- `has_mathtype_like`
- `patch_safety_level`
- `patch_action`
- `per_formula_records`

Each formula record includes:

- `index`
- `delimiter_type`
- `source_latex`
- `status`
- `error_message`
- `paragraph_index`
- `output_type`

See [docs/report_schema.md](docs/report_schema.md) for the full schema.

## Examples

Example documents live in [examples/](examples/):

- `demo_20_formulas.docx`
- `simple_latex.docx`
- `numbered_equations.docx`
- `thesis_style_equations.docx`
- `mixed_text_math.docx`

See [examples/README.md](examples/README.md) for demo instructions and report-reading notes.

Synthetic regression fixtures live in `tests/fixtures/`. These DOCX files are generated test fixtures, not real thesis, client, or production documents.

## Documentation

- [docs/design.md](docs/design.md): why OMML, no OLE, no macros, and DOCX patching first.
- [docs/limitations.md](docs/limitations.md): current boundaries.
- [docs/report_schema.md](docs/report_schema.md): JSON report fields.
- [docs/mathtype_compatibility.md](docs/mathtype_compatibility.md): OLE-safe handling and MathType compatibility roadmap.
- [docs/source_map.md](docs/source_map.md): source metadata and roundtrip design.
- [docs/official_adapter.md](docs/official_adapter.md): optional official MathType bridge rules.
- [docs/mathtype_official_adapter.md](docs/mathtype_official_adapter.md): v0.4 official adapter probe, safety rules, and failure behavior.
- [docs/semantic_reverse_reconstruction.md](docs/semantic_reverse_reconstruction.md): OMML to EquationIR, MathML / LaTeX rendering, and validation gates.

## Current Limits

AfterMath v0.4.1 core open-format path does not support:

- full LaTeX macro package compatibility
- MathType private format parsing
- fake MathType OLE generation
- bundled MathType runtime
- guaranteed OMML to MathType conversion
- proprietary object cloning
- GUI editing
- Microsoft Word plugin behavior
- complex cross-reference repair
- full thesis layout automation

Current support is focused on:

- DOCX LaTeX placeholders to OMML batch replacement
- editable Word equations
- source-preserving failures
- diagnostic reports
- safe patching of DOCX files that contain legacy MathType / OLE objects
- detection and reporting of MathType / OLE objects
- optional official MathType probe and safe failure reports

## Roadmap

- Better coverage of common LaTeX structures.
- Optional SVG / PNG fallback clearly marked in reports.
- More official MathType adapter coverage, only through user-installed official/public interfaces.
- Directory batch mode.
- Cross-reference preservation helpers.

Open formats first. Legacy objects preserved, not worshipped.

## License

MIT. See [LICENSE](LICENSE).
