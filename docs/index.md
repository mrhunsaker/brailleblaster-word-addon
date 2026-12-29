# BrailleBlaster Word Add-in

The BrailleBlaster Word Add-in is an authoring toolkit for preparing Microsoft Word documents that are intended to be imported into [BrailleBlaster](https://brailleblaster.org/) through Pandoc 3 and BrailleBlaster's BBX conversion pipeline.

Its central design principle is **semantic interchange, not visual imitation**. A document can look correct in Word and still import incorrectly if its paragraph styles, pagination markers, table structure, or equations are not represented in the DOCX package in a way the importer recognizes.

This project provides a Windows-first Word VBA/Ribbon foundation, a generated BANA style catalog, DOCX normalization and validation utilities, and regression tests against a pinned BrailleBlaster source revision.

## Project status

<figure markdown>
| Area | Current state |
|---|---|
| BANA paragraph styles | 26 plain numeric, 216 prefixed numeric, 90 semantic styles catalogued |
| Word Ribbon | RibbonX and VBA source implemented; desktop Word runtime validation remains outstanding |
| Toolbar icons | Five generated 96 × 96 BMP icons, black Braille-associated line art on pink |
| Native page breaks | Word page-break OOXML is covered by importer integration tests |
| Print/reference page labels | Authoring styles and candidate BBX mapping documented; production importer support is not enabled |
| Tables | Audit and separate DOCX normalization utility implemented; human review required |
| Math | Eight native OMML equation forms tested through Pandoc and the pinned BBX Lua writer |
| Compiled templates | No compiled `.dotm` or `.dotx` is committed |
| Full application validation | Requires testing in desktop Word and the personal BrailleBlaster build |
</figure>

The project is an implementation foundation, not a claim of production-ready end-to-end compatibility. See [Known limitations](known-limitations.md) and [Release readiness](release-readiness.md) before using it for a production braille publication.

## Quick start

1. Review [Installation and setup](getting-started.md).
2. Assemble the Word Ribbon from the checked-in RibbonX and VBA source.
3. Follow the [first authoring workflow](authoring-guide.md).
4. Run the DOCX preflight and import a copy into the target BrailleBlaster build.
5. Verify the imported BBX and translated braille output; do not rely on Word's visual layout alone.

## Documentation map

- **Authoring:** styles, page breaks, print-page markers, tables, equations, and Ribbon controls.
- **Import contract:** how DOCX structures flow through Pandoc and BBX, including the boundaries of the tests.
- **BBX BANA style coverage:** [all 332 catalogued BANA names, Word-friendly aliases, writer mapping, and validation limits](bbx-style-coverage.md).
- **BBX BANA style coverage:** all 332 catalogued BANA names, Word-friendly aliases, writer mapping, and validation limits.
- **Development:** repository architecture, testing, CI, contribution rules, security reporting, and release criteria.
- **Distribution:** [Automated Word release artifacts](automated-word-releases.md) describes tag-triggered .dotm and .docm packaging.

## Core interoperability rules

- Preserve exact BANA custom paragraph style names. Do not rename numeric styles or replace them with direct formatting.
- Use native Word page breaks, not blank paragraphs or floating objects, to represent pagination.
- Put explicit print-page labels in the document body, not only in headers or footers. The corresponding importer mapping is still a proposed personal-build integration.
- Keep tables rectangular: no merged cells and no nested tables.
- Create equations with Word's native equation editor (OMML), not screenshots or text boxes.
- Treat the Pandoc/BBX tests as regression evidence for the tested path, not as proof that every BrailleBlaster post-processing and braille-translation stage has been validated.

## Repository links

- [Source repository](https://github.com/mrhunsaker/brailleblaster-word-addon)
- [Implementation notes](implementation.md)
- [BBX Lua integration contract](BBX_LUA_INTEGRATION.md)
- [Security policy](security.md)
- [Contributing guide](contributing.md)
