# BBX Lua writer enhancement

## Source baseline

This directory contains the add-in project's working copy of BrailleBlaster's custom Pandoc writer, sourced from aphtech/brailleblaster commit 438c5dfbca274f9150196a5417b8286a4fbdb709. Keep the upstream pin visible and review upstream changes before rebasing or replacing this file.

## BANA style coverage

The writer keeps the existing special handling for numeric indent styles, page breaks, empty paragraphs, list paragraphs, and plain Word list styles. It adds a generated style-name map covering every active style in catalog/style-catalog.json (26 numeric, 216 prefixed, and 90 semantic styles), plus Word-friendly aliases from the pinned bana-styles.properties.

For a recognized custom paragraph style, the writer emits a UTD utd:overrideStyle attribute on the outer BBX node while preserving the node's existing BBX type. A default paragraph block is converted to bb:type="STYLE". The generic path supports ordinary paragraphs, list items, containers, and inline nodes without flattening their structure. The reserved DEFAULT and none names are deliberate no-ops.

The map is generated; do not hand-edit it. Run:

~~~sh
python tools/generate_bbx_style_map.py
~~~

The generated map is checked against all 332 active catalog names in unit tests.

## Print-page markers

The writer maps BB Print Page Number and BB Reference Page Number to BLOCK bb:type="PAGE_NUM". Labels are restricted to letters, digits, periods, and hyphens. Empty or markup-bearing values fail rather than silently emitting malformed BBX. This is a candidate personal-build integration and still requires full BrailleBlaster post-processing and UI validation.

## Validation

The GitHub Actions validation workflow points BBX_LUA_PATH at this repository's writer and retains the pinned upstream docx-page-break.lua filter. Tests exercise the writer with Pandoc 3, verify page-marker order relative to native page breaks, and retain the OMML-to-MathML regression fixture.

A passing Pandoc writer test is not proof that BrailleBlaster's Kotlin fixers, UTD style application, pagination, or MathCAT/Liblouis output are correct. Test representative documents in the personal BrailleBlaster build before treating any style as end-to-end supported.

## Licensing

The writer is derived from aphtech/brailleblaster at commit 438c5dfbca274f9150196a5417b8286a4fbdb709 and is licensed under GPL-3.0-only. The matching license text is in LICENSE.GPL-3.0.txt. The copied catalog/bana-styles.properties alias data is likewise marked GPL-3.0-only. The repository's root MPL-2.0 license does not relicense these separate components.
