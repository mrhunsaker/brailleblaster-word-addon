# BrailleBlaster Word Add-in

A Word authoring toolkit for creating DOCX documents that import predictably into BrailleBlaster through Pandoc 3 and the BrailleBlaster BBX filters.

## Current implementation

This branch establishes a Windows-first VBA/Ribbon foundation:

- Complete generated BANA paragraph-style catalog: 26 plain numeric styles, 216 prefixed styles across six families, and 90 semantic styles.
- Ribbon galleries for all catalogued prefixed and semantic styles, in addition to the dedicated 26-style numeric dropdown; automated tests verify the Ribbon and VBA callbacks map back to the exact catalog style names.
- Ribbon controls for numeric indent styles, pagination markers, table checks, and compatibility preflight.
- Five custom 96×96 BMP toolbar icons: black Braille-dot/functional line art on a pink tile, loaded by the `BBGetImage` VBA callback. CI generates and packages the icons with the Ribbon XML and VBA source.
- Commands for inserting a real page break and marking the first paragraph after it; native Word page breaks are supported by BrailleBlaster's existing DOCX import pipeline.
- Explicit print-page and reference-page authoring markers in the document body; these are not yet imported as BBX page numbers.
- Table and math preflight checks, plus Pandoc 3 OMML coverage for eight equation forms (fraction, radical, superscript, matrix, cases, integral, summation, and accented Greek) and BBX MathML writer integration.

CI validates the Ribbon image callback and generated BMP palette/dimensions, then publishes a `brailleblaster-word-ribbon-assets` artifact containing the source bundle and icon files. The repository contains reviewable source files, not compiled `.dotm` or `.dotx` files. See [docs/IMPLEMENTATION.md](docs/IMPLEMENTATION.md) for assembly instructions and limitations, and [docs/BBX_LUA_INTEGRATION.md](docs/BBX_LUA_INTEGRATION.md) for the proposed page-number mapping into BrailleBlaster's existing BBX page-number types.

## Compatibility contract

DOCX is a constrained interchange format. Visual appearance alone is not sufficient: style names, page breaks, equations, and table structures must survive Pandoc's DOCX reader. Prefer explicit named styles and body markers over headers, footers, floating objects, or direct visual formatting.

## Project status

Initial implementation foundation. End-to-end behavior must be verified against the supported Pandoc 3 version and BrailleBlaster import pipeline before production use.

## License

Mozilla Public License 2.0. See [LICENSE](LICENSE).
