# Implementation notes

## Architecture

This first milestone uses a Windows-first Word VBA/Ribbon architecture. Source is stored as text for review; distributable `.dotm` and `.dotx` artifacts are assembled in Word and are not committed as binaries.

1. Create a blank document and save it as `BrailleBlasterAuthoring.dotm`.
2. Import the modules from `vba/modules/` using the VBA editor.
3. Add `ribbon/customUI.xml` with a RibbonX editor. Callback names must match the VBA procedures.
4. Add exact named paragraph styles from `catalog/style-catalog.json`; numeric names such as `3-5` must not be renamed.
5. Save a separate `BrailleBlaster.dotx` based on the verified styles and starter content.

Use `tools/generate_style_catalog.py` with the authoritative upstream BANA XML and properties file to generate the complete style catalog. BrailleBlaster defines multiple prefixed numeric families (including list, index, exercise, poetry, glossary, and glossary-definition families); do not assume only L- or T-prefixed families exist.

## Marker conventions (initial; downstream mapping required)

- Style `BB Print Page Number`, literal text `[BB-PRINT-PAGE:12]`
- Style `BB Reference Page Number`, literal text `[BB-REFERENCE-PAGE:xii]`
- Style `BB Page Break First Paragraph` on the paragraph immediately following a real page break.

The marker insertion command places a separate marker paragraph immediately before the current paragraph. Place the cursor in the first content paragraph on the relevant print page before invoking it. These markers distinguish print, reference, and Braille page numbering. The current BrailleBlaster Lua filter does not yet establish mappings for these custom styles. A Pandoc Lua filter/BBX mapping and round-trip fixtures are required before claiming successful import.

## Tables

The rule is strict: tables are simple rectangular grids with no horizontal/vertical merges and no nested tables. The VBA ribbon command is an audit only. The OOXML normalizer removes `w:gridSpan`, `w:vMerge`, and legacy `w:hMerge` semantics across Word XML parts, expands horizontal spans into blank cells, and pads rows to a rectangular grid. It rejects nested tables rather than guessing how to flatten them.

Run the normalizer on a copy; it never overwrites the source:

```sh
python tools/normalize_docx_tables.py source.docx normalized.docx --report table-review.json
```

Original content stays in its original cell. Horizontal span expansion creates blank cells; vertical-merge continuation cell content is retained if present. The generated JSON report identifies rows where merge structures were removed. Review every normalized table for intended meaning and content placement, then verify Pandoc emits no row/column spans.

## Math

Use Word's built-in equation editor to create native OMML equations. Do not use screenshots, text boxes, SmartArt, or floating images as equations. Preflight reports native equation count; it cannot prove that all OMML constructs convert faithfully. Validate Pandoc's inline/display Math nodes and BrailleBlaster's downstream math conversion for fractions, roots, scripts, matrices, cases, integrals, summations, accents, operators, and Greek symbols.

## Page breaks and page-number placement

Use a real Word page break and apply `BB Page Break First Paragraph` to the next paragraph. Print/reference markers belong in the document body at the top of the corresponding print page, never solely in headers/footers. If a page starts with a page-number marker, it is the first page item; apply the continuation style to the first text paragraph after that marker.

## Next work

- Build actual `.dotx`/`.dotm` templates from the complete generated catalog and validate RibbonX callback behavior.
- Add a Pandoc Lua filter/BBX mapping for page markers and continuation semantics.
- Add OMML DOCX fixtures and automated Pandoc AST assertions.
- Run end-to-end tests against BrailleBlaster.
