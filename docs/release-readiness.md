# Release readiness

A release should not be cut solely because the Python test suite passes. This checklist separates source-level validation from desktop application and braille-production validation.

## Source and CI

- [ ] Catalog regeneration matches the checked-in snapshot.
- [ ] Unit and integration tests pass against the pinned upstream BrailleBlaster revision.
- [ ] Documentation builds with Zensical and Catppuccin.
- [ ] Ribbon assets package successfully and are included in the CI artifact.
- [ ] Dependency and GitHub Actions changes have been reviewed.
- [ ] Changelog and compatibility notes are updated.

## Desktop Word

- [ ] Ribbon XML loads in the target Word version.
- [ ] All VBA callbacks compile and execute.
- [ ] All five icons load from the adjacent asset directory.
- [ ] Numeric, prefixed, and semantic style galleries apply exact custom style names.
- [ ] Page-break command inserts a native page break and marks the following paragraph.
- [ ] Page marker commands place body paragraphs at the intended position.
- [ ] Table and compatibility preflight checks report expected results.
- [ ] Macro trust/signing/deployment requirements are documented for the target environment.

## BrailleBlaster personal build

- [ ] The candidate page-number mapping is added to the personal build's `bbx.lua` only after the accepted label grammar is confirmed.
- [ ] Arabic, Roman, and compound labels survive DOCX import.
- [ ] Empty or malformed markers fail safely.
- [ ] Native page breaks retain existing importer behavior.
- [ ] Marker ordering is correct around tables and page breaks.
- [ ] BBX save/reopen round trip preserves page-number nodes.
- [ ] Kotlin post-writer fixers and the desktop application accept the resulting BBX.

## Publication quality

- [ ] Tables have been reviewed for semantic content and reading order after normalization.
- [ ] MathML has been reviewed and translated through the production math pipeline.
- [ ] Print pagination and braille page references have been reconciled.
- [ ] Qualified braille/editorial review has been completed.
- [ ] Original source DOCX and normalization reports are archived.

## Release decision

Any unchecked item that affects the target workflow must be recorded as a release blocker or an explicitly accepted limitation. Do not describe the add-in as production-ready while the relevant end-to-end checks remain outstanding.
