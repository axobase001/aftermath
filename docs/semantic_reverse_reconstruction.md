# Semantic Reverse Reconstruction

AfterMath v0.4.1 adds a safe reverse pipeline for Word native OMML equations:

```text
Word OMML -> EquationIR -> Presentation MathML / LaTeX -> MathType validation gate
```

This is not MathType binary parsing. It reads open Word OMML XML and reconstructs a semantic intermediate representation that can be rendered to public source formats.

## Commands

Extract raw OMML:

```powershell
aftermath reverse extract-omml input.docx --out omml_inventory.json
```

Reconstruct EquationIR, LaTeX, and MathML:

```powershell
aftermath reverse omml-to-ir input.docx --out equations_ir.json
```

Validate a batch through the MathType validation gate:

```powershell
aftermath mathtype validate-batch equations_ir.json --out validation_report.json
```

Run a document-level semantic conversion dry-run:

```powershell
aftermath mathtype semantic-convert-doc input.docx --out output.docx --dry-run --report semantic.report.json
```

When the v0.4.2 UI / clipboard bridge is available, run staged replacement:

```powershell
aftermath mathtype semantic-convert-doc input.docx --out output.docx --engine ui-clipboard --max-equations 1
```

Increase from `--max-equations 1` to `3`, then `10`, then full conversion only after `verify-output` passes at each stage.

Repair a partial output by original equation index:

```powershell
aftermath mathtype repair-output partial.docx --out repaired.docx --equations 46,51
```

## EquationIR Coverage

The first reverse reader covers common paper equations:

- identifiers, numbers, and operators
- fractions
- superscripts and subscripts
- subscripts plus superscripts
- square roots and roots
- n-ary operators such as sums and integrals
- fences and brackets
- accents
- matrices and simple cases
- common functions such as `sin`, `cos`, `log`, `exp`, `max`, `min`, and `arctan`

Unsupported OMML nodes are recorded in `unsupported_features`. They do not crash the pipeline.

## MathType Gate

Semantic reconstruction is not enough to claim MathType conversion. AfterMath only replaces a formula when MathType validation and object generation are both confirmed.

If MathType can create a blank OLE object but cannot import MathML or LaTeX through an official route, AfterMath preserves the original OMML and reports:

```text
mathtype validation unavailable
```

This is intentional. A blank OLE object or preview image is not a valid converted equation.

## Safety

- The input document is never overwritten.
- `--dry-run` never creates an output DOCX.
- Failed validation preserves the original OMML.
- Full document replacement is blocked until `generate-one` proves a real MathType object can be created from source.
- UI / clipboard replacement preserves the original OMML if the inserted MathType object cannot be verified.
