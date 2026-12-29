# DOCX → Pandoc → BBX: importer contract

This page describes the tested interchange boundary. It is important to distinguish the parts already supported by the pinned BrailleBlaster importer from proposed add-in-specific behavior.

## Pipeline overview

```mermaid
flowchart TD
  A[Word document] --> B[DOCX OOXML package]
  B --> C[Preprocessing: page-break markers]
  C --> D[Pandoc 3 DOCX reader]
  D --> E[BBX Lua writer]
  E --> F[BBX XML]
  F --> G[BrailleBlaster post-writer fixers]
  G --> H[MathML and pagination processing]
  H --> I[Translation and review]
```

The production import command at the pinned upstream revision uses Pandoc's DOCX reader with style and empty-paragraph support and the custom `bbx.lua` writer. The page-break path also uses the production `docx-page-break.lua` filter and BrailleBlaster's `FixPageBreak` behavior.

## Pinned upstream baseline

- Repository: `aphtech/brailleblaster`
- Commit: `438c5dfbca274f9150196a5417b8286a4fbdb709`
- DOCX page-break preprocessor: `DocxPageBreaks.kt`
- Page-break Lua filter: `docx-page-break.lua`
- BBX writer: `bbx.lua`

The CI workflow checks out this exact revision so the integration assertions are reproducible against a known baseline. Updating the pin is a deliberate compatibility change and requires reviewing the upstream importer implementation and updating fixtures.

## Supported and proposed behavior

| Feature | Current evidence | Status |
|---|---|---|
| Native Word page breaks | Upstream preprocessing, Lua filter, and regression test | Supported by pinned importer path |
| BANA custom paragraph styles | Catalog and Ribbon mapping tests | Authoring catalog validated; actual style behavior still needs Word/import validation |
| Print/reference page markers | Candidate `Div` mapping tested by injection into a temporary writer copy | Proposed only; not in production writer |
| Rectangular tables | Normalizer plus Pandoc table structure test | Structural path tested; semantic review required |
| Native OMML equations | Pandoc Math AST and BBX MathML writer tests | Writer path tested; downstream math translation not covered |

## Page-number mapping boundary

The BBX model defines `BLOCK PAGE_NUM`, and the custom writer dispatches Word custom paragraph styles in `Div(s, attr)`. The candidate mapping extracts and validates plain page-label text and emits a standalone `BLOCK bb:type="PAGE_NUM"`. The branch deliberately does not modify the pinned upstream `bbx.lua`.

CI injects the candidate branch into a temporary copy of the production writer to test the proposed BBX output. That test is not evidence that a user's installed BrailleBlaster build accepts the custom mapping. See [BBX Lua integration contract](BBX_LUA_INTEGRATION.md) for the proposed patch and required regression matrix.

## Test scope boundaries

The automated integration tests cover selected DOCX fixtures and writer behavior. They do not:
- execute the full desktop BrailleBlaster application;
- validate every upstream post-writer fixer;
- run MathCAT/Liblouis translation for all math;
- validate final braille pagination against a print publication;
- test every Word version or template deployment configuration.

The personal build must be validated end-to-end before print production.
