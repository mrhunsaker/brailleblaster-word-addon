# Page breaks and page numbers

Pagination carries semantic information in accessible and braille publishing workflows. This project distinguishes a true document page break from an explicit print-page label.

## Native page breaks

Use Word's native page-break command or the add-in Ribbon command. The add-in inserts a WordprocessingML `w:br w:type="page"` break and marks the following paragraph with `BB Page Break First Paragraph`.

At the pinned BrailleBlaster revision, the importer path recognizes:
1. native `w:br w:type="page"` and active `w:pageBreakBefore` properties in DOCX preprocessing;
2. private-use markers emitted by `DocxPageBreaks`;
3. page-break BBX nodes emitted by `docx-page-break.lua`;
4. `FixPageBreak`, which applies new-page-before behavior to the following BBX block.

The custom paragraph style is an authoring cue and preflight signal. It is not what causes the importer to paginate. Do not replace native breaks with the style alone.

## Print-page labels

Word's visible page number is not necessarily the print-page number that should be represented in the braille document. Headers and footers can contain dynamic `PAGE` fields, and their field results may be stale in a DOCX package. This add-in therefore provides body paragraph styles:
- `BB Print Page Number`
- `BB Reference Page Number`

Both are intended to represent a standalone print-page label at the top of the corresponding print page. Both are proposed to map to `<BLOCK bb:type="PAGE_NUM">value</BLOCK>` in BBX. Neither means an inline cross-reference.

## Required authoring convention

1. Finalize print pagination before assigning labels.
2. Place the cursor in the first content paragraph of the relevant print page.
3. Insert the marker so it becomes the first body item on that page.
4. Use only the literal label in the marker paragraph, such as `12`, `xii`, or `A-3`.
5. Remove or do not rely on the corresponding header/footer `PAGE` field.
6. Recheck every marker after edits that may change pagination.

The Ribbon command rejects selections in headers, footers, and table cells. If a page begins with a table, insert a body paragraph immediately before the table and put the marker there. Marker insertion can itself affect pagination, so verify the result in the final print layout.

## Importer support status

**Important:** the stock importer does not yet support these two custom page-number styles. The mapping described in [BBX Lua integration](BBX_LUA_INTEGRATION.md) is a proposed patch and is not enabled in the repository's production source. CI injects the candidate mapping into a temporary copy of the pinned `bbx.lua` solely to test the proposed output contract.

Do not report print/reference markers as successfully imported page numbers until the personal BrailleBlaster build has the custom `bbx.lua` branch, end-to-end tests, and a save/reopen validation.

## Regression checks

The integration contract requires tests for Arabic, Roman, and compound labels; empty values; adjacent markers; markers before tables; markers after native breaks; and absence of invented values from header/footer fields. See [BBX Lua integration](BBX_LUA_INTEGRATION.md).
