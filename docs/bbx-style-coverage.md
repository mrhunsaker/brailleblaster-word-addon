# BBX BANA style coverage

## Current mapping scope

The maintained writer at https://github.com/mrhunsaker/brailleblaster-word-addon/blob/main/bbx/bbx.lua is based on the pinned upstream BrailleBlaster writer at commit 438c5dfbca274f9150196a5417b8286a4fbdb709.

It recognizes all 332 active BANA style names from the generated catalog:

| Family | Count | Writer behavior |
|---|---:|---|
| Plain numeric indent | 26 | Existing numeric indent branch emits UTD style override |
| Prefixed indent | 216 | Exact BANA style override via generated style map |
| Semantic | 90 | Exact BANA style override via generated style map |
| **Total** | **332** | |

The writer also recognizes Word-friendly aliases defined in the pinned bana-styles.properties. For example, Heading 1 resolves to Centered Heading, and List 1 resolves to L1-3.

The generic path adds utd:overrideStyle to the outer BBX BLOCK, CONTAINER, or INLINE node while preserving its bb:type. A default paragraph BLOCK is emitted as bb:type="STYLE". This is intended to preserve list/table/math structure rather than flatten it into ordinary text. The reserved DEFAULT, none, and Span names are deliberately treated as no-ops because they are base/inline definitions rather than ordinary paragraph-style overrides.

## What the map does not establish

A style-name mapping is not the same as a verified style definition. It ensures that a recognized DOCX custom style reaches the BBX writer with a canonical UTD override name. It does not prove:

- the named style exists in the target BrailleBlaster UTD configuration;
- the target UTD formatter applies the expected indent, runover, spacing, keep-with-next, or other properties;
- style aliases and custom-style names are identical across every BrailleBlaster version;
- table, spatial-math, play, TPage, or other specialized structures are correctly represented by every possible DOCX input;
- the final embossed or displayed braille is correct.

These remain validation targets in the personal BrailleBlaster build. Unsupported or structurally incompatible cases should be added as explicit exceptions with fixtures, not silently guessed.

## Regenerate the map

The map is generated from the checked-in catalog and pinned Word-friendly alias properties:

~~~sh
python tools/generate_bbx_style_map.py
~~~

The command updates only the marked generated block in bbx/bbx.lua. CI reruns the generator and fails if the committed writer differs from the generated output.

## Tests

The unit test verifies that every active catalog style appears in the embedded map and that representative aliases resolve to their canonical names. Pandoc integration tests execute the maintained writer with representative prefixed and semantic styles, page markers, native page breaks, and native OMML equations.

A passing test confirms Pandoc-to-BBX writer behavior only. Full validation must additionally run BrailleBlaster's Kotlin fixers, UTD formatting, pagination, and braille translation in the personal build.
