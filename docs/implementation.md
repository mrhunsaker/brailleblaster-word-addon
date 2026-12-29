# Architecture and implementation

## Design goals

The add-in aims to make Word documents structurally predictable for BrailleBlaster import. It is not a general-purpose Word formatting add-in and does not attempt to infer semantic meaning from arbitrary visual layouts.

The implementation has four layers:

1. **Word authoring surface:** RibbonX controls and VBA callbacks.
2. **Authoring metadata:** exact BANA paragraph styles and add-in-specific styles.
3. **DOCX preparation:** validation and a separate table-normalization utility.
4. **Interchange tests:** Pandoc 3, the pinned production Lua filters/writer, and generated BBX assertions.

## Repository layout

| Path | Responsibility |
|---|---|
| `catalog/style-catalog.json` | Generated BANA style snapshot |
| `catalog/README.md` | Catalog source and regeneration details |
| `ribbon/customUI.xml` | RibbonX definition |
| `vba/modules/RibbonCallbacks.bas` | Ribbon callbacks and document checks |
| `tools/generate_style_catalog.py` | BANA catalog generator |
| `tools/normalize_docx_tables.py` | DOCX OOXML table normalizer |
| `tools/build_ribbon_icons.py` | Black-on-pink BMP icon generator |
| `tools/package_ribbon_assets.py` | Source bundle packager |
| `tests/` | Unit and integration tests |
| `.github/workflows/validate.yml` | Catalog, test, docs, and asset CI |
| `docs/BBX_LUA_INTEGRATION.md` | Candidate page-number writer contract |

## Word layer

The Ribbon is declared in XML and delegates to public VBA procedures. The VBA module applies styles, inserts native page breaks, creates body page markers, audits table structure, and performs a compatibility preflight. It also provides the `BBGetImage` callback used by five image buttons.

The repository stores reviewable source, not a compiled `.dotm` or `.dotx`. A template must be assembled and verified in desktop Word.

## Style catalog

The catalog is generated from the pinned upstream BANA XML and properties file. The exact names are retained because they are used as DOCX style identifiers. It contains 26 plain numeric styles, 216 prefixed numeric styles, and 90 active semantic styles. See [BANA style catalog](style-catalog.md).

## DOCX table normalizer

The normalizer edits relevant Word XML parts, removes merge metadata, expands horizontal spans into blank cells, pads rows, and rejects nested tables. It writes a separate output and produces a review report. It is not a semantic table reconstruction engine.

## Importer boundary

The upstream importer already handles native Word page breaks. The print/reference page-number styles are only authoring markers until the custom mapping is applied in the personal BrailleBlaster build. The proposed mapping is intentionally late-stage work and is not silently enabled in this repository.

## Documentation architecture

The docs use Markdown pages and a MkDocs-compatible configuration file. Zensical builds the site and the `catppuccin-zensical` package supplies the Catppuccin theme. This avoids introducing a custom documentation plugin or a second source format.
