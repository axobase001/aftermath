# MathType Compatibility Layer Roadmap

AfterMath does not generate fake MathType objects. It treats legacy MathType / OLE objects as historical document artifacts that must be preserved unless a user explicitly asks for a safe migration attempt.

Open formats first. Legacy objects preserved, not worshipped.

## v0.1.1: OLE-Safe Patching

Implemented behavior:

- Pre-scan `word/document.xml` for LaTeX placeholders before writing.
- Do not rewrite documents with zero placeholders by default.
- Provide `--copy-if-noop` for byte-for-byte no-op copies.
- Detect `word/embeddings/*`, OLE relationships, `w:object`, `o:OLEObject`, `Equation.DSMT*`, and MathType-like markers.
- Mark OLE-heavy no-placeholder documents as `no_rewrite_recommended`.
- Patch only `word/document.xml` when placeholders exist.
- Preserve relationships, embedded binary parts, media, custom XML, settings, themes, and unknown zip entries.

## Three Compatibility Layers

AfterMath supports legacy MathType documents in three layers:

1. Preserve and inspect existing MathType / OLE objects.
2. Generate open, editable, MathType-compatible equation packages based on OMML plus source metadata.
3. Optionally use a locally installed official MathType bridge when an official/public interface is available.

## v0.2.0: MathType Backward Compatibility

Implemented behavior:

- `inspect-mathtype` reports suspected MathType / OLE object positions.
- `inventory` writes JSON / Markdown equation inventories.
- Existing OLE objects and preview images are preserved during placeholder patching.
- `extract-preview` exports preview images for manual verification.
- `migrate-mathtype --to omml` supports user-provided mapping files.
- Best-effort migration to OMML is attempted only from public sources:
  - existing OMML
  - alt text
  - embedded MathML if present
  - accessible equation text if present
  - user-provided mapping files

If AfterMath can only see private OLE binary data, migration does not run. The report says: `private OLE binary; no public equation source found`.

## v0.3.0: MathType-Compatible Generation

Implemented behavior:

- `patch --target mathtype-compatible` generates editable OMML, not OLE.
- AfterMath writes `word/customXml/aftermath_equations.xml`.
- `extract-source` recovers source LaTeX from the source map.
- `roundtrip` exports recovered LaTeX as Markdown.

The target is a MathType-compatible package in the practical sense: Word can open the document, equations are editable, and source LaTeX is traceable. It is not a proprietary MathType object.

## v0.4.0: Optional Official Bridge Probe

AfterMath v0.4.0 adds `aftermath mathtype probe` and a gated `mathtype-official` target. The adapter checks local Word COM, MathType installation evidence, registered OLE classes, and MathType Word add-in evidence.

Conversion is enabled only when a non-interactive official route is confirmed. If the only available evidence is a dialog-based ribbon command or a registered `Equation.DSMT4` class that Word cannot instantiate through COM, AfterMath reports `recommended_engine=unavailable` and leaves the document unchanged.

See [mathtype_official_adapter.md](mathtype_official_adapter.md).

## v0.4.2: UI / Clipboard Source Import Bridge

AfterMath v0.4.2 adds a Windows-only bridge for environments where Microsoft Word and MathType are installed locally.

Implemented behavior:

- `mathtype ui-probe` opens a temporary MathType OLE editor and inventories menus, controls, and candidate commands.
- `mathtype clipboard-probe` tries public source payloads through the clipboard.
- `mathtype generate-one-ui` generates one MathType object only if the output verifies as non-empty.
- `mathtype verify-output` checks Word openability, OLE counts, non-empty embedded object sizes, and suspicious empty OLE objects.
- `semantic-convert-doc --engine ui-clipboard` applies the same bridge to OMML equations after the one-formula gate succeeds.

This route automates the user's installed MathType UI. It still does not parse, construct, or clone MathType private binaries.

See [mathtype_ui_bridge.md](mathtype_ui_bridge.md).

## Non-Goals

- Fake MathType OLE generation.
- MathType private binary reverse engineering.
- Guaranteed OMML to MathType conversion on every MathType version.
- Proprietary object cloning.
