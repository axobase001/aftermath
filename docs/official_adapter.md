# Official MathType Adapter

AfterMath does not bundle MathType and does not depend on MathType for its core workflow.

The v0.4.0 official adapter probe exists, but conversion remains gated behind confirmed public automation paths. The adapter may convert documents only when all of these are true:

- The user has legally installed MathType locally.
- MathType exposes an official or public interface on that machine.
- The interface can import a public source format such as LaTeX, MathML, or OMML.
- The interface can export a documented output without reverse engineering.

## Commands

Probe the local Word / MathType capability:

```powershell
aftermath mathtype probe
```

Attempt official conversion only when the probe reports an available engine:

```powershell
aftermath mathtype convert-doc input.docx --out output.docx --engine auto
aftermath patch input.docx --out output.docx --target mathtype-official
```

See [mathtype_official_adapter.md](mathtype_official_adapter.md) for the detailed behavior and report fields.

## Failure Behavior

If MathType is not installed or no official interface is available, the adapter must fail clearly and recommend:

```text
--target omml
--target mathtype-compatible
```

## Non-Goals

- No bundled proprietary MathType runtime.
- No private binary reverse engineering.
- No fake `Equation.DSMT4` generation.
- No VBA macro injection.
- No license bypass.
