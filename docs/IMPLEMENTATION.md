# Implementation notes

## Architecture

This first milestone uses a Windows-first Word VBA/Ribbon architecture. Source is stored as text for review; distributable `.dotm` and `.dotx` artifacts are assembled in Word and are not committed as binaries.

1. Create a blank document and save it as `BrailleBlasterAuthoring.dotm`.
2. Import the modules from `vba/modules/` using the VBA editor.
3. Add `ribbon/customUI.xml` with a RibbonX editor. Callback names must match the VBA procedures.
4. Generate the toolbar images with `python tools/package_ribbon_assets.py --output dist`, then copy the generated `dist/BrailleBlasterRibbonIcons` folder beside the `.dotm`. The five buttons use 96×96 BMP icons with black Braille-associated functional line art on a pink background. `BBGetImage` loads the matching BMP by Ribbon control ID; if the icon folder is absent, controls retain their text labels.
5. Add exact named paragraph styles from `catalog/style-catalog.json`; numeric names such as `3-5` must not be renamed.
6. Save a separate `BrailleBlaster.dotx` based on the verified styles and starter content.

Use `tools/generate_style_catalog.py` with the authoritative upstream BANA XML and properties file to regenerate the complete style catalog. The current catalog snapshot contains 26 plain numeric styles, 216 prefixed styles across the L, I, E, P, G, and T families, and 90 semantic styles. The Ribbon exposes the prefixed families and semantic styles through galleries; the 26 plain numeric styles remain in their dedicated dropdown. Exact custom style names are retained. The glossary-definition friendly-name properties do not correspond to a separate `GD` style family in the current XML snapshot.

## Marker conventions and importer compatibility

- `BB Page Break First Paragraph` identifies the first paragraph after a native Word page break for authoring review. It is not itself an importer directive.
- `BB Print Page Number` and `BB Reference Page Number` are proposed paragraph styles for explicit body page-number values. They are not yet supported by the stock importer.
- Use literal page labels in the styled paragraphs (for example, `12`, `xii`, or `A-3`), not visible sentinel strings such as `[BB-PRINT-PAGE:12]`.

The current BrailleBlaster DOCX importer already handles native Word page breaks: its `DocxPageBreaks` preprocessor replaces `w:br w:type="page"` and active `w:pageBreakBefore` properties with private-use marker text; `docx-page-break.lua` turns those markers into BBX page-break nodes; and `FixPageBreak` applies a new-page-before option to the next BBX block. Therefore, use real Word page breaks rather than relying on the custom paragraph style to trigger pagination. The style is retained as an authoring cue and can be used by preflight. The authoring CI test verifies native `w:br` page-break OOXML and retention of the named paragraph style; upstream BrailleBlaster has its own `PandocDocxPageBreakTest` suite for importer behavior.

### Page-number integration boundary

The production Pandoc command uses `docx+styles+empty_paragraphs` and the custom writer `bbx.lua`. That writer already dispatches Word custom paragraph styles in `Div(s, attr)`, including `BB Page Break` and `BB Empty Paragraph`. The BBX model already defines both `BLOCK PAGE_NUM` and `SPAN PAGE_NUM`. A candidate mapping and test contract are documented in [BBX Lua integration](BBX_LUA_INTEGRATION.md).

Both `BB Print Page Number` and `BB Reference Page Number` mean an explicit print-page label; both are intended to produce `BLOCK PAGE_NUM`. The latter is not an inline TOC/cross-reference marker. The candidate mapping is deliberately not enabled in this add-in yet; it must be tested with the actual Pandoc DOCX reader and post-writer fixers. Do not treat the markers as successfully imported page numbers until the personal BrailleBlaster build has the custom `bbx.lua` mapping and end-to-end regression tests.

The add-in CI checks the proposed mapping by injecting the candidate `Div` branch into a temporary copy of the pinned production `bbx.lua` and asserting the emitted BBX `BLOCK PAGE_NUM` nodes. It also runs the production `docx-page-break.lua` filter and mirrors the upstream `DocxPageBreaks` OOXML preprocessing so page-break ordering can be regression-tested. This validates the Lua writer contract, not the Java `FixPageBreak` post-processing step in the full desktop application.

The marker insertion command places a separate marker paragraph immediately before the current body paragraph. Page-break and page-marker commands reject header/footer and table-cell selections. If a print page begins with a table, first create a body paragraph immediately before that table and insert the marker there. Place the cursor in the first content paragraph on the relevant print page before invoking the command. The add-in does not automatically convert or relocate Word `PAGE` fields from headers/footers: remove those fields and insert body markers with page values verified against the final paginated document. Recheck after edits because adding markers can change pagination.

## Tables

The rule is strict: tables are simple rectangular grids with no horizontal/vertical merges and no nested tables. The VBA ribbon command is an audit only. The OOXML normalizer removes `w:gridSpan`, `w:vMerge`, and legacy `w:hMerge` semantics across Word XML parts, expands horizontal spans into blank cells, and pads rows to a rectangular grid. It rejects nested tables rather than guessing how to flatten them.

Run the normalizer on a copy; it never overwrites the source:

```sh
python tools/normalize_docx_tables.py source.docx normalized.docx --report table-review.json
```

Original content stays in its original cell. Horizontal span expansion creates blank cells; vertical-merge continuation cell content is retained if present. The generated JSON report identifies rows where merge structures were removed. Review every normalized table for intended meaning and content placement. CI builds a Word table with horizontal and vertical merges, normalizes it, imports it through Pandoc 3, and asserts every Pandoc table cell has row span 1 and column span 1. This is a structural regression check, not a substitute for human review.

## Math

Use Word's built-in equation editor to create native OMML equations. Do not use screenshots, text boxes, SmartArt, or floating images as equations. CI creates a DOCX fixture with a fraction, square root, superscript, matrix, cases expression, integral, summation, and an accented Greek symbol. It verifies that Pandoc 3 converts all eight OMML objects to Math AST nodes. A second integration check runs the pinned production `bbx.lua` writer and asserts that all eight become MathML inline nodes in BBX. This verifies DOCX-to-Pandoc-to-BBX MathML generation; it does not execute BrailleBlaster's Kotlin `FixMathML` or the downstream MathCAT/Liblouis translation. Those remain required personal-build/end-to-end checks before release.

## Page breaks and page-number placement

Use the Ribbon command with the cursor at the beginning of the paragraph that must start on the new page. It inserts a real Word page break and applies `BB Page Break First Paragraph` to the following paragraph. BrailleBlaster's existing DOCX importer recognizes native Word page breaks through its `DocxPageBreaks` preprocessing, Pandoc Lua filter, and `FixPageBreak` stage; the custom paragraph style is an authoring cue, not the mechanism that creates the page break. Print-page markers belong in the document body at the top of the corresponding print page, never solely in headers/footers. If a page starts with a page-number marker, it is the first page item; apply the continuation style to the first text paragraph after that marker. Do not infer page numbers from Word `PAGE` fields during import; their field results may be stale.

## Next work

- Confirm the print-versus-reference page-number semantics using representative Word documents.
- Apply and test the proposed custom-style mapping in the personal build's `bbx.lua` as a late integration step.
- Build actual `.dotx`/`.dotm` templates and validate RibbonX callbacks in desktop Word.
- Expand OMML coverage and validate BBX output plus Braille math translation.
- Run end-to-end tests against the supported BrailleBlaster release.


## Word Ribbon toolbar and icon assets

The BrailleBlaster tab's pagination and document-check controls use custom BMP images generated by `tools/build_ribbon_icons.py`. Each icon has a pink tile background (`#F4A7C8`) and black Braille-dot motif plus a functional symbol: page break, print-page marker, reference marker, table grid, or preflight check. The image callback maps the Ribbon control IDs to fixed filenames and loads them from the `BrailleBlasterRibbonIcons` folder beside the macro-enabled template.

Build the icons and source bundle:

```sh
python tools/package_ribbon_assets.py --output dist
```

This creates `dist/BrailleBlasterRibbonIcons/*.bmp` and `dist/BrailleBlasterWordRibbonSourceBundle.zip`. The ZIP includes the Ribbon XML, VBA module, implementation notes, install instructions, and all five images. It is a source-and-assets bundle, not a compiled Word template. GitHub Actions runs the same packaging step after tests and publishes the output as the `brailleblaster-word-ribbon-assets` artifact.

