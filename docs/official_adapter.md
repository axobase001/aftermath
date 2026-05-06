# Official MathType Adapter

AfterMath does not bundle MathType and does not depend on MathType for its core workflow.

A future official adapter may exist only when all of these are true:

- The user has legally installed MathType locally.
- MathType exposes an official or public interface on that machine.
- The interface can import a public source format such as LaTeX, MathML, or OMML.
- The interface can export a documented output without reverse engineering.

## Expected Commands

Future commands may look like:

```powershell
aftermath mathtype probe
aftermath mathtype convert --latex "\frac{a}{b}" --out output.docx
aftermath patch input.docx --out output.docx --target mathtype-official
```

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
