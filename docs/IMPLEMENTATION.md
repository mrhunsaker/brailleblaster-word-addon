# Implementation notes

## Architecture

This first milestone uses a Windows-first Word VBA/Ribbon architecture. Source is stored as text for review; distributable `.dotm` and `.dotx` artifacts are assembled in Word and are not committed as binaries.

1. Create a blank document and save it as `BrailleBlasterAuthoring.dotm`.
2. Import the modules from `vba/modules/` using the VBA editor.
3. Add `ribbon/customUI.xml` with a RibbonX editor. Callback names must match the VBA procedures.
4. Add exact named paragraph styles from `catalog/style-catalog.json`; numeric names such as `3-5` must not be renamed.
5. Save a separate `BrailleBlaster.dotx` based on the verified styles and starter content.

Use `tools/generate_style_catalog.py` with the authoritative upstream BANA XML and properties file to regenerate the complete style catalog. The current catalog snapshot contains 26 plain numeric styles, 216 prefixed styles across the L, I, E, P, G, and T families, and 92 semantic styles. The Ribbon exposes the prefixed families and semantic styles through galleries; the 26 plain numeric styles remain in their dedicated dropdown. Exact custom style names are retained. The glossary-definition friendly-name properties do not correspond to a separate `GD` style family in the current XML snapshot.

## Marker conventions and importer compatibility

- `BB Page Break First Paragraph` identifies the first paragraph after a native Word page break for authoring review. It is not itself an importer directive.
- `BB Print Page Number` with literal text `[BB-PRINT-PAGE:12]` is a proposed authoring marker only.
- `BB Reference Page Number` with literal text `[BB-REFERENCE-PAGE:xii]` is a proposed authoring marker only.

The current BrailleBlaster DOCX importer already handles native Word page breaks: its `DocxPageBreaks` preprocessor replaces `w:br w:type="page"` and active `w:pageBreakBefore` properties with private-use marker text; `docx-page-break.lua` turns those markers into BBX page-break nodes; and `FixPageBreak` applies a new-page-before option to the next BBX block. Therefore, use real Word page breaks rather than relying on the custom paragraph style to trigger pagination. The style is retained as an authoring cue and can be used by preflight. The new CI test verifies that the authoring contract produces native `w:br` page-break OOXML and retains the named paragraph style; importer-side behavior is established by the upstream BrailleBlaster implementation and its own `PandocDocxPageBreakTest` suite.

Print/reference markers are not yet mapped by the current importer to BBX page-number elements. Keep them as explicitly marked body paragraphs for review only; do not treat them as successfully imported page numbers. A future importer change and end-to-end round-trip fixtures are required. The marker insertion command places a separate marker paragraph immediately before the current paragraph. Place the cursor in the first content paragraph on the relevant print page before invoking it.

## Tables

The rule is strict: tables are simple rectangular grids with no horizontal/vertical merges and no nested tables. The VBA ribbon command is an audit only. The OOXML normalizer removes `w:gridSpan`, `w:vMerge`, and legacy `w:hMerge` semantics across Word XML parts, expands horizontal spans into blank cells, and pads rows to a rectangular grid. It rejects nested tables rather than guessing how to flatten them.

Run the normalizer on a copy; it never overwrites the source:

```sh
python tools/normalize_docx_tables.py source.docx normalized.docx --report table-review.json
```

Original content stays in its original cell. Horizontal span expansion creates blank cells; vertical-merge continuation cell content is retained if present. The generated JSON report identifies rows where merge structures were removed. Review every normalized table for intended meaning and content placement. CI builds a Word table with horizontal and vertical merges, normalizes it, imports it through Pandoc 3, and asserts every Pandoc table cell has row span 1 and column span 1. This is a structural regression check, not a substitute for human review.

## Math

Use Word's built-in equation editor to create native OMML equations. Do not use screenshots, text boxes, SmartArt, or floating images as equations. CI creates a DOCX fixture with a fraction, square root, and superscript, then runs Pandoc 3 with `-f docx+styles+empty_paragraphs -t json` and asserts that all three become Math AST nodes. This verifies DOCX-to-Pandoc recognition, not BrailleBlaster's final math translation. Expand the fixture to matrices, cases, integrals, summations, accents, operators, and Greek symbols, then test the BBX output and MathCAT/Liblouis pipeline before release.

## Page breaks and page-number placement

Use the Ribbon command with the cursor at the beginning of the paragraph that must start on the new page. It inserts a real Word page break and applies `BB Page Break First Paragraph` to the following paragraph. BrailleBlaster's existing DOCX importer recognizes native Word page breaks through its `DocxPageBreaks` preprocessing, Pandoc Lua filter, and `FixPageBreak` stage; the custom paragraph style is an authoring cue, not the mechanism that creates the page break. Print/reference markers belong in the document body at the top of the corresponding print page, never solely in headers/footers. If a page starts with a page-number marker, it is the first page item; apply the continuation style to the first text paragraph after that marker. The add-in does not automatically convert or relocate Word `PAGE` fields from headers/footers: remove those fields and insert body markers with page values verified against the final paginated document. Recheck after edits because adding markers can change pagination.

## Next work

- Build actual `.dotx`/`.dotm` templates and validate RibbonX callbacks in desktop Word.
- Add a tested importer-side mapping for print/reference page markers and continuation semantics. Do not claim custom marker support until the BrailleBlaster DOCX importer recognizes it.
- Expand OMML coverage and validate BBX output plus Braille math translation.
- Run end-to-end tests against the supported BrailleBlaster release.
