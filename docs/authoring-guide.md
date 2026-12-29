# First authoring workflow

This workflow describes a conservative process for creating a Word document intended for BrailleBlaster import. It assumes the target publication's print pagination and braille transcription requirements are known.

## 1. Start from a controlled template

Use the reviewed `BrailleBlasterAuthoring.dotm` or a derived `.dotx` template. Confirm that the document uses the exact style names expected by the catalog. Avoid importing arbitrary third-party templates whose styles may have the same visible labels but different internal names or definitions.

## 2. Apply paragraph styles semantically

Use the numeric indent dropdown for one of the 26 plain numeric styles, or the prefixed/semantic galleries for the other catalog entries. Apply a style to the paragraph itself; do not simulate indentation with spaces, tabs, or repeated manual formatting.

The catalog records exact style names from the pinned upstream BANA XML. The friendly names are display labels only. The underlying Word style name is the interchange key.

## 3. Insert pagination

Place the cursor at the beginning of the paragraph that must begin on a new page and invoke the page-break command. It inserts a native Word page break and applies `BB Page Break First Paragraph` to the following paragraph as an authoring cue.

Do not use a sequence of blank paragraphs to force a page. Word's pagination can change with fonts, printer metrics, and edits.

## 4. Add explicit print-page labels when needed

The print-page and reference-page commands insert a body paragraph carrying the corresponding authoring style. The literal label should be a simple value such as `12`, `xii`, or `A-3`.

Place the marker as the first body item on the matching print page. Do not rely on a header/footer `PAGE` field. The current stock importer does not yet map these two authoring styles to BBX `PAGE_NUM`; that mapping is a documented candidate for the personal BrailleBlaster build, not a production capability of this branch. See [Page breaks and page numbers](pagination.md).

## 5. Keep tables simple

Use a rectangular table with the same number of cells in every row. Do not merge cells horizontally or vertically, and do not nest one table inside another. If an incoming DOCX contains merges, use the normalizer on a copy and review the report and every resulting table manually.

## 6. Create equations natively

Use Word's built-in equation editor. Equations should remain native Office Math Markup Language (OMML) structures in the DOCX package. Do not paste equations as screenshots, floating images, or text boxes.

## 7. Run preflight and inspect the import

Run the Ribbon compatibility checks, then the Python validation tools. Import a copy into the exact BrailleBlaster build used for the publication. Review:
- paragraph style recognition and nesting;
- page-break positions and first paragraphs;
- explicit print-page marker behavior, if the personal importer has been customized;
- table cell order and content;
- equation structure and braille math translation;
- final pagination after all edits.

## 8. Freeze and archive the source

Keep the original DOCX, any normalized copy, the JSON normalization report, and the imported output together. Record the Word version, Pandoc version, BrailleBlaster build/commit, and any local `bbx.lua` changes. Do not overwrite the original source during normalization.
