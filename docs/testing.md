# Testing and continuous integration

The validation workflow is intended to detect drift in authoring assets and selected DOCX-to-BBX contracts. A passing CI run is necessary but not sufficient for release.

## Run tests locally

Install Python dependencies and Pandoc 3, then run:

```sh
python -m pip install python-docx pillow
python -m unittest discover -s tests -v
python tools/package_ribbon_assets.py --output dist
```

For the importer integration tests, provide the pinned BrailleBlaster Lua files:

```sh
export BBX_LUA_PATH=/path/to/brailleblaster-core/src/main/dist/programData/pandoc/lua/bbx.lua
export DOCX_PAGE_BREAK_LUA_PATH=/path/to/brailleblaster-core/src/main/dist/programData/pandoc/lua/docx-page-break.lua
python -m unittest discover -s tests -v
```

On PowerShell, use `$env:BBX_LUA_PATH = "..."` and `$env:DOCX_PAGE_BREAK_LUA_PATH = "..."`.

## CI stages

The GitHub Actions workflow:
1. checks out this repository;
2. checks out BrailleBlaster at the pinned commit;
3. installs Pandoc, Python, python-docx, and Pillow;
4. regenerates the BANA catalog and compares it to the checked-in JSON;
5. runs the unit and DOCX/Pandoc/BBX integration tests;
6. builds the five toolbar images and source ZIP;
7. uploads `brailleblaster-word-ribbon-assets` as a workflow artifact.

The docs site should also be built in CI so broken navigation, Markdown syntax, or theme configuration is detected before merge.

## What each test group establishes

- **Catalog and Ribbon tests:** exact style inventory, Ribbon item IDs, VBA mappings, callback definitions.
- **Page-break tests:** native Word page-break OOXML and ordering through the importer marker/filter contract.
- **Table tests:** merge normalization, rectangular Pandoc table shape, malformed and nested table handling.
- **Math tests:** eight OMML structures become Pandoc Math nodes and BBX MathML nodes through the pinned writer.
- **Ribbon asset tests:** five BMP files exist, have the expected dimensions/format/palette, and are packaged.

## Interpreting a failure

A catalog comparison failure means generated JSON differs from the checked-in snapshot. Inspect the first differing line and determine whether the source files, ordering, metadata, or catalog itself changed. Do not bypass the comparison to make CI green.

A Pandoc/BBX test failure means the expected interchange contract no longer matches the pinned tools or fixture. Review the generated DOCX, Pandoc AST, Lua writer output, and upstream change before adjusting expectations.

A successful workflow does not validate desktop Word, compiled templates, full BrailleBlaster post-processing, or downstream braille translation. Those require manual and end-to-end checks.
