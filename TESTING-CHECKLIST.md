# BrailleBlaster Word Add-in — Printable Testing Checklist

**Purpose:** Record evidence that the Word authoring workflow produces a DOCX that imports and behaves correctly in the target BrailleBlaster build.

## Test record

- Tester: __________________________________  Date: __________________
- Word version/build: ________________________  Windows: ______________
- Pandoc version: ___________________________  BrailleBlaster version/commit: __________________
- Personal `bbx.lua` revision (if applicable): ________________________
- Test document / fixture: __________________  Output DOCX / BBX: _____________________________

> Print this checklist and mark an item only after observing the result. Write N/A with a reason where a test does not apply. Record failures and attach screenshots, logs, DOCX/BBX files, and braille proof as appropriate. Green CI is not a substitute for desktop Word or end-to-end BrailleBlaster testing.

## 1. Build, installation, and trust

- [ ] Record the exact source commit and test environment.
- [ ] Run `python -m unittest discover -s tests -v`; record the result.
- [ ] Run `python tools/package_ribbon_assets.py --output dist`; confirm successful packaging.
- [ ] Confirm the bundle contains Ribbon XML, VBA source, install instructions, implementation notes, and five BMP icons.
- [ ] Install RibbonX and VBA into a disposable test `.dotm` first.
- [ ] Place `BrailleBlasterRibbonIcons` beside the template and verify all five BMP files.
- [ ] Reopen Word; confirm the Ribbon loads without errors.
- [ ] Confirm macros are enabled only through an approved trusted location/signing policy. Do not weaken global macro security.
- [ ] Record Trust Center, signing, or organization policy restrictions.

Notes / evidence: ____________________________________________________________

## 2. BANA styles and Ribbon galleries

- [ ] Confirm all 26 plain numeric indent styles are available.
- [ ] Test low, middle, and high numeric styles; verify exact underlying style names.
- [ ] Confirm all six prefixed families (L, I, E, P, G, T) are represented.
- [ ] Test representative styles from every prefixed family, including boundary values where available.
- [ ] Confirm the semantic gallery contains the intended semantic styles.
- [ ] Test representative headings, lists, notes, poetry, and other relevant semantic styles.
- [ ] Verify friendly display labels do not replace canonical Word style names.
- [ ] Save, close, and reopen the DOCX; verify style assignments persist.
- [ ] Import into BrailleBlaster; inspect BBX style dispatch and UTD override behavior.

Notes / evidence: ____________________________________________________________

## 3. Icons and VBA callbacks

- [ ] Page-break icon loads and callback executes.
- [ ] Print-page marker icon loads and callback executes.
- [ ] Reference-page marker icon loads and callback executes.
- [ ] Table-audit icon loads and callback executes.
- [ ] Compatibility-preflight icon loads and callback executes.
- [ ] All icons render as black functional artwork on solid pink (#F4A7C8).
- [ ] No callback produces a compile error, unexpected dialog, or silent failure.
- [ ] Missing icon-folder behavior is understood and documented.

Notes / evidence: ____________________________________________________________

## 4. Page breaks and following-paragraph marker

- [ ] Insert a page break using the Ribbon command.
- [ ] Confirm the DOCX contains a native Word page break, not a blank-page workaround.
- [ ] Confirm the immediately following paragraph receives `BB Page Break First Paragraph`.
- [ ] Test before ordinary text, a heading, and a list/structured paragraph.
- [ ] Test consecutive page breaks; record observed behavior.
- [ ] Save, close, and reopen; verify break and marker persist.
- [ ] Import into BrailleBlaster; verify the intended new-page behavior.
- [ ] Confirm the marker style adds no unwanted visible content or text changes.

Notes / evidence: ____________________________________________________________

## 5. Print and reference page markers

- [ ] Insert a print-page marker as a body paragraph at the top of its corresponding print page.
- [ ] Insert a reference-page marker at the intended body location.
- [ ] Confirm exact custom paragraph style names are applied.
- [ ] Test Arabic (12), Roman (xii), and compound (A-3) labels.
- [ ] Confirm the paragraph contains only the permitted literal label; no prefix or extra markup.
- [ ] Confirm page labels are not left solely in headers or footers.
- [ ] Test markers adjacent to page breaks, tables, and headings.
- [ ] Confirm ordering and placement after import.
- [ ] If using the personal-build `bbx.lua` mapping, verify each marker becomes the intended BBX `PAGE_NUM` node.
- [ ] Save/reopen BBX; confirm page-number nodes and labels persist.
- [ ] Verify final pagination and page references in BrailleBlaster.

**Boundary:** Stock importer support must not be assumed. The maintained writer mapping is a personal-build integration requiring end-to-end validation.

Notes / evidence: ____________________________________________________________

## 6. Tables — rectangular grids only

- [ ] Confirm source tables have no merged cells.
- [ ] Confirm source tables have no nested tables.
- [ ] Run the Ribbon table audit and record warnings.
- [ ] If normalization is needed, work on a copy and retain the original DOCX.
- [ ] Run `tools/normalize_docx_tables.py`; retain its JSON review report.
- [ ] Inspect every normalized row for a consistent column count.
- [ ] Inspect blank cells introduced by span expansion or row padding.
- [ ] Manually verify headers, row/column relationships, reading order, and meaning.
- [ ] Import into BrailleBlaster and inspect table structure/navigation.
- [ ] Confirm no content was lost, duplicated, or moved to the wrong cell.
- [ ] Obtain editorial/braille review for complex or semantically important tables.

Notes / evidence: ____________________________________________________________

## 7. Mathematics — native Word equations

- [ ] Confirm every equation is native Word OMML, not a screenshot, floating image, or text-box approximation.
- [ ] Test a fraction.
- [ ] Test a square root.
- [ ] Test superscripts and subscripts.
- [ ] Test a matrix.
- [ ] Test a cases expression.
- [ ] Test an integral.
- [ ] Test a summation.
- [ ] Test accented symbols and Greek characters.
- [ ] Confirm Pandoc recognizes each equation as a Math AST node.
- [ ] Confirm the BBX writer emits the expected MathML inline representation.
- [ ] Inspect MathML after Kotlin fixers in the personal BrailleBlaster build.
- [ ] Translate using the production MathCAT/Liblouis configuration.
- [ ] Review braille math indicators, grouping, punctuation, and mathematical meaning.

Notes / evidence: ____________________________________________________________

## 8. Compatibility preflight and negative tests

- [ ] Run preflight on a clean known-good document.
- [ ] Confirm it detects merged or nested tables.
- [ ] Confirm it detects unsupported PAGE fields in headers/footers.
- [ ] Confirm it detects page breaks whose following paragraph lacks the authoring marker.
- [ ] Confirm it detects missing or malformed body page markers where expected.
- [ ] Test a deliberately malformed marker; verify safe failure.
- [ ] Test a document with no issues; confirm the report is clear.
- [ ] Confirm warnings distinguish authoring cues from importer-enforced behavior.
- [ ] Review every warning; record why any warning is accepted.

Notes / evidence: ____________________________________________________________

## 9. Pandoc and BrailleBlaster end-to-end import

- [ ] Record the exact Pandoc 3 version, command, and options.
- [ ] Confirm whether stock or maintained `bbx.lua` was used; record path and revision.
- [ ] Inspect generated BBX for expected BLOCK/CONTAINER/INLINE nodes, style overrides, page breaks, and page-number nodes.
- [ ] Open the BBX in the target personal BrailleBlaster build.
- [ ] Confirm Kotlin post-writer fixers complete without errors.
- [ ] Confirm UTD formatting completes without errors.
- [ ] Confirm pagination is stable and page breaks land correctly.
- [ ] Confirm print/reference labels are retained and correctly positioned.
- [ ] Confirm tables preserve structure and reading order.
- [ ] Confirm MathML is accepted and translated by the production math pipeline.
- [ ] Save, close, and reopen; repeat key checks.

Notes / evidence: ____________________________________________________________

## 10. Final output and editorial review

- [ ] Compare print pagination with the source publication.
- [ ] Reconcile print-page labels and braille page references.
- [ ] Inspect headings, lists, notes, poetry, and semantic structures in final output.
- [ ] Inspect tables and math in final braille output.
- [ ] Complete qualified braille/editorial review.
- [ ] Archive source DOCX, normalized DOCX (if applicable), review report, BBX, logs, and final proof.
- [ ] Record known limitations and unresolved defects.
- [ ] Remove confidential or personal data from logs/artifacts before sharing.

Notes / evidence: ____________________________________________________________

## 11. Release gate

- [ ] All required checks pass, or each N/A/failure has an explicit rationale.
- [ ] Release-blocking defects are resolved.
- [ ] CI is green for the exact release commit.
- [ ] Release notes and compatibility limitations are current.
- [ ] Compiled VBA project has been tested in desktop Word.
- [ ] `WORD_VBA_PROJECT_B64` is configured from the approved compiled VBA project.
- [ ] Release tag uses exact `vYYYY.MM.DD` format and a real calendar date.
- [ ] Published release artifacts and SHA-256 checksums are verified.

**Overall result:**  ☐ PASS   ☐ PASS WITH DOCUMENTED LIMITATIONS   ☐ FAIL / BLOCKED

**Open defects / blockers:** __________________________________________________  
______________________________________________________________________________

**Tester signature:** ______________________________  **Date:** ______________

**Reviewer signature:** ____________________________  **Date:** ______________
