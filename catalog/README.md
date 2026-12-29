# Style catalog generation

`catalog/style-catalog.json` is a generated snapshot of the authoritative BrailleBlaster BANA style definitions. Its source commit is recorded in the JSON metadata. The current snapshot is pinned to:

- Repository: `aphtech/brailleblaster`
- Commit: `438c5dfbca274f9150196a5417b8286a4fbdb709`
- Definitions: `brailleblaster-core/src/main/dist/programData/utd/BANA.styleDefs.xml`
- Friendly names: `brailleblaster-core/src/main/dist/programData/lang/bana-styles.properties`

Run the generator with both source files from the same upstream commit:

```sh
python tools/generate_style_catalog.py \
  --style-defs /path/to/BANA.styleDefs.xml \
  --friendly-names /path/to/bana-styles.properties \
  --source-commit 438c5dfbca274f9150196a5417b8286a4fbdb709 \
  --output catalog/style-catalog.json
```

The generator preserves exact DOCX style names, captures plain numeric styles, discovers prefixed numeric families from active XML style elements, and stores friendly names separately. XML comments are ignored, so disabled/commented-out style definitions are not exposed in the catalog. It also retains the three add-in-specific paragraph styles. Do not regenerate from files taken from different upstream commits.
