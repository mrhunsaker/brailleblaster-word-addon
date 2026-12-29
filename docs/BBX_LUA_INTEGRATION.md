# BBX Lua integration contract

## Scope

This document defines the proposed DOCX-to-BBX contract for the two page-number authoring styles. It is based on the BrailleBlaster importer and custom writer at upstream commit `438c5dfbca274f9150196a5417b8286a4fbdb709`. It is an integration specification, not a claim that the current released importer supports these markers.

The custom writer is `brailleblaster-core/src/main/dist/programData/pandoc/lua/bbx.lua`. The DOCX import command uses Pandoc's `docx+styles+empty_paragraphs` reader and passes Word custom paragraph styles to the writer as `Div` attributes. The existing writer's `Div` function already recognizes `BB Page Break` and `BB Empty Paragraph`, so the page-number styles should be handled there rather than by inserting visible sentinel strings into user content.

## Proposed style-to-BBX mapping

| Word paragraph style | Meaning | Proposed BBX output |
| --- | --- | --- |
| `BB Print Page Number` | A print-page indicator at the start of a print page | `<BLOCK bb:type="PAGE_NUM">value</BLOCK>` |
| `BB Reference Page Number` | A page-number token within reference/TOC text | `<BLOCK bb:type="DEFAULT"><SPAN bb:type="PAGE_NUM">value</SPAN></BLOCK>` |

The mapping intentionally uses existing BBX types rather than inventing a new namespace or element. `BBX.BLOCK.PAGE_NUM` and `BBX.SPAN.PAGE_NUM` both exist in the current BBX model. The latter is already used for page-number spans in inline/TOC contexts, and the upgrader knows how to promote a default block containing only a page-number span to a page-number block.

**Semantic distinction must be confirmed with the intended document examples before enabling this mapping.** If “reference page number” means a page number that is itself the print-page indicator rather than an inline/TOC reference, it should map to `BLOCK PAGE_NUM` as well. Do not silently conflate these meanings.

## DOCX authoring rules

1. Each marker is a standalone paragraph with exactly one of the named paragraph styles.
2. The paragraph contains the literal page label only, for example `12`, `xii`, or `A-3`; do not include a visible prefix such as `[BB-PRINT-PAGE:...]`.
3. Keep the print-page marker as the first body item on the corresponding print page. Do not leave the only page number in a header or footer.
4. Keep a reference-page marker inline in its reference/TOC entry if the intended meaning is an inline page reference. A standalone marker paragraph is not equivalent to an inline reference.
5. A marker must not contain multiple paragraphs, a table, an image, or an equation.
6. Do not infer page numbers from Word's `PAGE` field during import. Field results may be stale; use explicit, verified values after final pagination.

## Proposed `bbx.lua` implementation

Add these branches inside the existing `Div(s, attr)` function, immediately after the existing `BB Page Break` and `BB Empty Paragraph` branches. Reuse the existing `getCustomStyle` helper. The page-number text must be extracted from the Pandoc-rendered block rather than copied from an untrusted attribute.

```lua
    if customStyle == "BB Print Page Number" then
      local value = removeTags(s)
      value = string.gsub(value, "^%s+", "")
      value = string.gsub(value, "%s+$", "")
      if value == "" then
        error("BB Print Page Number must contain a page label")
      end
      return '<BLOCK bb:type="PAGE_NUM">' .. value .. '</BLOCK>'
    end

    if customStyle == "BB Reference Page Number" then
      local value = removeTags(s)
      value = string.gsub(value, "^%s+", "")
      value = string.gsub(value, "%s+$", "")
      if value == "" then
        error("BB Reference Page Number must contain a page label")
      end
      return '<BLOCK bb:type="DEFAULT"><SPAN bb:type="PAGE_NUM">'
        .. value .. '</SPAN></BLOCK>'
    end
```

This is a candidate patch, not yet a verified implementation. Before adopting it, verify Pandoc's exact `Div` input for a DOCX paragraph with each custom style. In particular, test whether `removeTags(s)` preserves escaped text and whether the reference style must be emitted as an inline span in an existing paragraph instead of a standalone block. If inline placement is required, use a dedicated Pandoc AST filter that replaces a styled marker paragraph/inline node in context; do not emit nested `BLOCK` elements.

## Required end-to-end regression tests

Run the actual BrailleBlaster Pandoc command, including the production `bbx.lua` and the same post-writer fixers. Assert the resulting XML, not only Pandoc JSON:

- A print marker containing `12` produces exactly one `BLOCK bb:type="PAGE_NUM"` with text `12`.
- Roman labels such as `xii` and compound labels such as `A-3` survive unchanged.
- A reference marker produces exactly one `SPAN bb:type="PAGE_NUM"` in the intended reference/TOC context.
- Markers are removed from their original style wrappers; no literal authoring prefix or private-use marker remains.
- Empty markers fail clearly instead of creating empty page-number nodes.
- Adjacent page markers, marker before a table, and marker after a native page break retain document order.
- A native Word page break still becomes the existing page-break/new-page-before behavior. The page-number mapping must not change `DocxPageBreaks`, `docx-page-break.lua`, or `FixPageBreak` semantics.
- Existing non-marker custom styles and numeric indent styles retain their current behavior.
- DOCX with header/footer `PAGE` fields but no body marker does not invent a BBX page-number node.

## Integration order

1. Confirm the semantic distinction and representative DOCX samples.
2. Add the custom-style branches to the personal build's `bbx.lua` (last-stage customization, as planned).
3. Add the end-to-end fixtures and assertions to the personal BrailleBlaster build.
4. Verify the imported BBX opens in BrailleBlaster, that page-number navigation/formatting recognizes the nodes, and that a save/reopen round trip preserves them.
5. Only then update the Word add-in documentation from “proposed authoring marker” to “supported importer mapping”.

## Upstream implementation facts used

- `PandocArchiverLoader` invokes `--from=docx+styles+empty_paragraphs`, then `--to=bbx.lua`, and runs `FixPageBreak` and other fixers on the resulting BBX.
- The current `bbx.lua` writer dispatches Word custom paragraph styles in `Div(s, attr)`; it already has explicit handling for `BB Page Break` and `BB Empty Paragraph`.
- The BBX model defines both `BLOCK PAGE_NUM` and `SPAN PAGE_NUM`.
- The existing page-break path is separate: `DocxPageBreaks` marks native OOXML breaks, `docx-page-break.lua` emits page-break nodes, and `FixPageBreak` applies the new-page-before option to the following block.
