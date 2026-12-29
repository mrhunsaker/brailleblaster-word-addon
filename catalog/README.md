# Style catalog generation

The checked-in JSON is an initial bootstrap catalog. The authoritative catalog must be regenerated from these files in the BrailleBlaster source repository:

- `brailleblaster-core/src/main/dist/programData/utd/BANA.styleDefs.xml`
- `brailleblaster-core/src/main/dist/programData/lang/bana-styles.properties`

Run:

```sh
python tools/generate_style_catalog.py \
  --style-defs /path/to/BANA.styleDefs.xml \
  --friendly-names /path/to/bana-styles.properties \
  --output catalog/style-catalog.json
```

The generator preserves the exact style names, captures plain numeric styles, discovers every prefixed numeric family from the XML (for example list/index/exercise/poetry/glossary families), and stores friendly names separately. It intentionally does not assume that only L- or T-prefixed families exist.
