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

## v0.2.0: MathType-Aware Compatibility Layer

Planned behavior:

- `inspect` reports every suspected MathType / OLE object position.
- Existing OLE objects and preview images are preserved during placeholder patching.
- Preview images can be extracted for manual verification.
- Best-effort migration to OMML is attempted only from public sources:
  - existing OMML
  - alt text
  - embedded MathML if present
  - accessible equation text if present
  - user-provided mapping files

If AfterMath can only see private OLE binary data, migration must not run. The report should say: `private OLE binary; no public equation source found`.

## Optional Official Bridge

If a user has a licensed MathType installation and MathType exposes an official COM/API/export interface, AfterMath may later provide an optional bridge command. That bridge must be disabled by default, must not be required for core AfterMath behavior, and must not reverse-engineer or bypass licensing.

## Non-Goals

- Fake MathType OLE generation.
- MathType private binary reverse engineering.
- Guaranteed OMML to MathType conversion.
- Proprietary object cloning.
