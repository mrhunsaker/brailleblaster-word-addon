# BBX Lua integration contract

## Scope

This document defines the proposed DOCX-to-BBX contract for the two page-number authoring styles. It is based on the BrailleBlaster importer and custom writer at upstream commit `438c5dfbca274f9150196a5417b8286a4fbdb709`. It is an integration specification, not a claim that the current released importer supports these markers.

The custom writer is `brailleblaster-core/src/main/dist/programData/pandoc/lua/bbx.lua`. The DOCX import command uses Pandoc's `docx+styles+empty_paragraphs` reader and passes Word custom paragraph styles to the writer as `Div` attributes. The existing writer's `Div` function already recognizes `BB Page Break` and `BB Empty Paragraph`, so the page-number styles should be handled there rather than by inserting visible sentinel strings into user content.

## Proposed style-to-BBX mapping

| Word paragraph style | Meaning | Proposed BBX output |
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

## Proposed `bbx.lua` implementation

Add this branch inside the existing `Div(s, attr)` function, immediately after the existing `BB Page Break` and `BB Empty Paragraph` branches. Reuse the existing `getCustomStyle` helper and `removeGenericTags` function. The page-number text must be extracted from the Pandoc-rendered block rather than copied from an untrusted attribute. The add-in CI now injects this candidate branch into a temporary copy of the pinned production writer and checks the resulting BBX XML; it does not modify the upstream writer.

```lua
    local function pageNumberBlock(s, styleName)
      local value = removeGenericTags(s)
      value = string.gsub(value, "^%s+", "")
      value = string.gsub(value, "%s+$", "")
      -- Accept common print labels (12, xii, A-3); reject markup,
      -- whitespace, and characters that could corrupt the BBX XML.
      if value == "" or string.match(value, "^[A-Za-z0-9%.%-]+$") == nil then
        error(styleName .. " must contain one plain print-page label")
      end
      return '<BLOCK bb:type="PAGE_NUM">' .. value .. '</BLOCK>'
    end

    if customStyle == "BB Print Page Number" then
      return pageNumberBlock(s, customStyle)
    end
    if customStyle == "BB Reference Page Number" then
      return pageNumberBlock(s, customStyle)
    end
```

This is a candidate patch, not yet a verified implementation. Before adopting it, verify Pandoc's exact `Div` input for a DOCX paragraph with each custom style. The candidate deliberately accepts only ASCII letters, digits, periods, and hyphens. Verify this label grammar against actual print-page conventions before enabling it. Because accepted characters exclude XML metacharacters, the returned text cannot inject BBX markup. Empty labels and unexpected inline markup must fail rather than produce malformed BBX.

## Required end-to-end regression tests

Run the actual BrailleBlaster Pandoc command, including the production `bbx.lua` and the same post-writer fixers. Assert the resulting XML, not only Pandoc JSON:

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
2. Add the custom-style branches to the personal build's `bbx.lua` (last-stage customization, as planned).
3. Add the end-to-end fixtures and assertions to the personal BrailleBlaster build.
4. Verify the imported BBX opens in BrailleBlaster, that page-number navigation/formatting recognizes the nodes, and that a save/reopen round trip preserves them.
5. Only then update the Word add-in documentation from “proposed authoring marker” to “supported importer mapping”.

## Upstream implementation facts used

- `PandocArchiverLoader` invokes `--from=docx+styles+empty_paragraphs`, then `--to=bbx.lua`, and runs `FixPageBreak` and other fixers on the resulting BBX.
- The current `bbx.lua` writer dispatches Word custom paragraph styles in `Div(s, attr)`; it already has explicit handling for `BB Page Break` and `BB Empty Paragraph`.
- The BBX model defines both `BLOCK PAGE_NUM` and `SPAN PAGE_NUM`.
- The existing page-break path is separate: `DocxPageBreaks` marks native OOXML breaks, `docx-page-break.lua` emits page-break nodes, and `FixPageBreak` applies the new-page-before option to the following block.
