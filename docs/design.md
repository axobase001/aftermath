# Design

AfterMath is intentionally narrow. It focuses on one workflow: patch LaTeX placeholders inside `.docx` files into editable Word OMML equations while preserving legacy DOCX package parts.

## Why OMML

OMML is Word's native equation XML format. If the output is OMML, the equation is editable in Microsoft Word without MathType, images, OLE objects, VBA macros, or manual conversion dialogs.

The point of AfterMath is not to build another equation editor. The useful path is to produce DOCX files that Word already understands.

## Why No OLE

OLE equation objects are fragile, proprietary, hard to batch safely, and often require installed desktop components. They also make automated document repair difficult because failures can be hidden inside binary object payloads.

AfterMath does not generate OLE objects and does not parse MathType private binary formats. If a document contains OLE or MathType-like objects, AfterMath reports them and leaves them untouched.

If no LaTeX placeholders are found, `patch` does not rewrite the DOCX by default. This prevents historical OLE-heavy files from being damaged by an unnecessary unzip/repack cycle. Users who need an output file can pass `--copy-if-noop`, which performs a byte-for-byte copy.

## Why No Macros

Macros create security warnings, are blocked in many institutions, and make reproducible batch conversion harder. AfterMath runs outside Word and patches the DOCX package directly.

## Why DOCX Patching First

The first release proves the end-to-end document workflow:

1. Find LaTeX placeholders in a DOCX.
2. Convert supported LaTeX to OMML.
3. Write the OMML back into the DOCX.
4. Preserve ordinary text, paragraph structure, and equation numbering where possible.
5. Report every failure instead of silently pretending success.

This is more valuable than a large standalone converter that never proves the final Word document opens correctly.

## Safe Package Rewriting

When patching is necessary, AfterMath rewrites only `word/document.xml`. Other zip entries are copied through unchanged, including relationships, `word/embeddings/*`, media, custom XML, settings, themes, fonts, and unknown parts.

Open formats first. Legacy objects preserved, not worshipped.
