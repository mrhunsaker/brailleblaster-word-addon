# BANA style catalog

The catalog in `catalog/style-catalog.json` is generated from the BANA style definitions shipped with BrailleBlaster. It is pinned to upstream repository `aphtech/brailleblaster`, commit `438c5dfbca274f9150196a5417b8286a4fbdb709`.

## Catalog inventory

| Category | Count | Ribbon presentation |
|---|---:|---|
| Plain numeric indent styles | 26 | Dedicated dropdown |
| Prefixed numeric styles | 216 | Family galleries |
| Semantic styles | 90 | Semantic gallery |
| **Total active styles** | **332** | |

The six prefixed numeric families are `L`, `I`, `E`, `P`, `G`, and `T`. Prefixes are part of the exact style name. Do not strip them or infer semantics from visual indentation alone.

Two disabled definitions present in XML comments are intentionally excluded: `Stage Directions Prose 5-5` and `Stage Directions Prose 7-5`.

## Exact names versus friendly labels

The Word custom style name is the machine-facing identifier used by the DOCX importer. Friendly names from `bana-styles.properties` are for display and must not replace or rewrite the underlying style name. Do not rename a style to make it more readable.

The catalog also contains `styleProperties`, a snapshot of selected source XML properties, and `requiredAddonStyles`, which lists add-in-specific paragraph styles. These custom authoring styles are not counted among the 332 upstream BANA styles.

## Regenerate the catalog

Check out the same upstream commit for both source files, then run:

```sh
python tools/generate_style_catalog.py \
  --style-defs /path/to/BANA.styleDefs.xml \
  --friendly-names /path/to/bana-styles.properties \
  --source-commit 438c5dfbca274f9150196a5417b8286a4fbdb709 \
  --output catalog/style-catalog.json
```

Never mix the XML and properties file from different upstream revisions. The generator ignores commented-out XML definitions and preserves exact names.

## Validation

The test suite checks:
- all 26 numeric style names are unique and syntactically valid;
- Ribbon gallery entries correspond exactly to the catalog;
- VBA callback mappings resolve to the exact style names;
- all 90 semantic styles appear in the same indexed order in RibbonX and VBA;
- disabled/commented-out styles are absent.

The GitHub Actions workflow regenerates the catalog from the pinned upstream checkout and compares the generated JSON byte-for-byte with the checked-in snapshot. A mismatch means either the generator/catalog changed or the generation inputs/order are not reproducible; it must be resolved before merging.
