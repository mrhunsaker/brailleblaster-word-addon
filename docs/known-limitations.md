# Known limitations

This page is intentionally explicit about what the current branch does not establish.

## Word and template limitations

- The repository does not contain a compiled `.dotm` or `.dotx`.
- RibbonX callbacks and `LoadPicture` behavior have not been validated in a live desktop Word session.
- Icon loading depends on a `BrailleBlasterRibbonIcons` directory beside the template.
- No signed installer, code-signing workflow, or managed enterprise deployment package is included.
- Header/footer `PAGE` field migration is not automated.

## Importer limitations

- Print-page and reference-page marker styles are not supported by the stock importer. Their BBX mapping remains a candidate patch for the personal BrailleBlaster build.
- The candidate page-number mapping is tested by injecting it into a temporary copy of the pinned `bbx.lua`; the upstream file is not modified.
- The full BrailleBlaster desktop application and every Kotlin post-writer fixer are not executed by this repository's CI.
- The upstream source pin is a test baseline, not a promise that every current or future BrailleBlaster release behaves identically.

## Table limitations

- Normalization cannot recover the semantic intent of merged cells.
- Horizontal spans expand into blank cells; this may require editorial repair.
- Nested tables are rejected rather than flattened.
- Human review of every normalized table is mandatory.

## Math limitations

- Eight OMML forms are covered by the current fixture.
- The tests establish Pandoc Math AST and BBX MathML writer output only.
- They do not prove MathCAT/Liblouis translation correctness or coverage for every notation form.

## Accessibility and production limitations

- The add-in is a document-authoring aid, not an accessibility conformance checker.
- A passing preflight does not establish that a document is fully accessible or that the final braille is correct.
- Qualified editorial, transcription, and braille review remain required.
