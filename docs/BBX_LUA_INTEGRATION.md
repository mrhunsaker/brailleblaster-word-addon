# BBX Lua integration contract

## Scope

This document defines the DOCX-to-BBX contract for the page-number authoring styles and the project's expanded BANA style mapping. The maintained writer at bbx/bbx.lua is based on upstream BrailleBlaster commit 438c5dfbca274f9150196a5417b8286a4fbdb709. It is a project-side writer enhancement, not a claim that the stock BrailleBlaster distribution has been changed.

The upstream writer is `brailleblaster-core/src/main/dist/programData/pandoc/lua/bbx.lua`; this project maintains a separately licensed working copy at `bbx/bbx.lua`. The DOCX import command uses Pandoc's `docx+styles+empty_paragraphs` reader and passes Word custom paragraph styles to the writer as `Div` attributes. The writer's `Div` function recognizes `BB Page Break` and `BB Empty Paragraph`, and now handles the two page-number styles as well.

## Writer-level style-to-BBX mapping

| Word paragraph style | Meaning | Writer BBX output |
| --- | --- | --- |
| `BB Print Page Number` | A print-page indicator at the start of a print page | `<BLOCK bb:type="PAGE_NUM">value</BLOCK>` |
| `BB Reference Page Number` | An alternate authoring style for a print-page number | `<BLOCK bb:type="PAGE_NUM">value</BLOCK>` |

Both authoring styles represent the same semantic object: an explicit print-page label. They therefore map to the existing `BBX.BLOCK.PAGE_NUM` type. `BBX.SPAN.PAGE_NUM` remains available for inline page-number references produced by other content; neither add-in style means a TOC/cross-reference token.

## DOCX authoring rules

1. Each marker is a standalone paragraph with exactly one of the named paragraph styles.
2. The paragraph contains the literal page label only, for example `12`, `xii`, or `A-3`; do not include a visible prefix such as `[BB-PRINT-PAGE:...]`.
3. Keep the print-page marker as the first body item on the corresponding print page. Do not leave the only page number in a header or footer.
4. Both styles are standalone print-page markers; do not use either for an inline TOC/cross-reference page number.
5. A marker must not contain multiple paragraphs, a table, an image, or an equation.
6. Do not infer page numbers from Word's `PAGE` field during import. Field results may be stale; use explicit, verified values after final pagination.

## Maintained bbx.lua implementation

The project now maintains a working copy at bbx/bbx.lua. It contains the page-marker branch and a generated BANA style map. For a recognized style, the writer attaches utd:overrideStyle to the outer BBX node and preserves the node's existing bb:type. Default paragraph blocks become bb:type="STYLE". The generic mapping covers ordinary paragraphs, list items, containers, and inline nodes. Numeric indent styles, list paragraph handling, page breaks, and page-number markers continue to use dedicated paths.

The generated map covers all 332 active names in catalog/style-catalog.json and Word-friendly aliases from catalog/bana-styles.properties. The reserved DEFAULT and none names intentionally remain no-ops. Regenerate and verify it with:

~~~sh
python tools/generate_bbx_style_map.py
python -m unittest tests.test_bbx_style_coverage -v
~~~

The page-number mapping accepts only ASCII letters, digits, periods, and hyphens. Empty labels or labels containing unexpected markup fail rather than emit a malformed BBX node. The exact label grammar should still be checked against representative production print documents.

The maintained writer is exercised directly by the Pandoc integration tests. The upstream BrailleBlaster writer remains untouched; the project file must be copied into the personal build only at the planned late stage, followed by full application validation.

## Required end-to-end regression tests

Run Pandoc 3 against the maintained project writer and, in the personal BrailleBlaster build, repeat the same fixtures through the production importer and post-writer fixers. Assert the resulting XML, not only Pandoc JSON:

- A marker in either style containing `12` produces exactly one `BLOCK bb:type="PAGE_NUM"` with text `12`.
- Arabic, Roman, and compound labels such as `12`, `xii`, and `A-3` survive unchanged.
- Both marker styles produce exactly one `BLOCK bb:type="PAGE_NUM"`.
- Markers are removed from their original style wrappers; no literal authoring prefix or private-use marker remains.
- Empty markers fail clearly instead of creating empty page-number nodes.
- Adjacent page markers, marker before a table, and marker after a native page break retain document order.
- A native Word page break still becomes the existing page-break/new-page-before behavior. The page-number mapping must not change `DocxPageBreaks`, `docx-page-break.lua`, or `FixPageBreak` semantics.
- Existing non-marker custom styles and numeric indent styles retain their current behavior.
- DOCX with header/footer `PAGE` fields but no body marker does not invent a BBX page-number node.

## Integration order

1. Confirm the accepted page-label grammar against representative print documents.
2. After the Word authoring and importer contracts are stable, copy the reviewed bbx/bbx.lua into the personal build as the last-stage customization.
3. Add the end-to-end fixtures and assertions to the personal BrailleBlaster build.
4. Verify the imported BBX opens in BrailleBlaster, that page-number navigation/formatting recognizes the nodes, and that a save/reopen round trip preserves them.
5. Only then describe the page-marker mapping as end-to-end supported; retain the distinction between this project writer and the unchanged stock importer.

## Upstream implementation facts used

- `PandocArchiverLoader` invokes `--from=docx+styles+empty_paragraphs`, then `--to=bbx.lua`, and runs `FixPageBreak` and other fixers on the resulting BBX.
- The current `bbx.lua` writer dispatches Word custom paragraph styles in `Div(s, attr)`; it already has explicit handling for `BB Page Break` and `BB Empty Paragraph`.
- The BBX model defines both `BLOCK PAGE_NUM` and `SPAN PAGE_NUM`.
- The existing page-break path is separate: `DocxPageBreaks` marks native OOXML breaks, `docx-page-break.lua` emits page-break nodes, and `FixPageBreak` applies the new-page-before option to the following block.
