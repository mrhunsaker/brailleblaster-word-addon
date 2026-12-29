# Contributing

Contributions are welcome when they improve the correctness, maintainability, accessibility, or documented interoperability of the authoring workflow.

Before opening a change, read the [Code of conduct](code-of-conduct.md) and [Security policy](security.md).

## Start with an issue

For a defect or proposed feature, describe:
- the user-facing problem;
- the expected Word/DOCX/Pandoc/BBX behavior;
- a minimal reproducible DOCX or synthetic fixture;
- the BrailleBlaster commit and Pandoc version involved;
- whether the change affects the importer contract or only the authoring interface.

Do not attach confidential publication material. Create a minimal synthetic document instead.

## Development setup

```sh
python -m venv .venv
python -m pip install --upgrade pip
python -m pip install python-docx pillow
```

Install Pandoc 3 separately. For the documentation toolchain:

```sh
python -m pip install -r requirements-docs.txt
zensical serve
```

## Branch and commit discipline

- Work on a focused feature or fix branch.
- Keep changes scoped and reviewable.
- Do not modify the pinned upstream BrailleBlaster source as part of this repository's test setup.
- Do not silently change exact BANA style names.
- Do not claim support for a feature that is only represented by a candidate patch or synthetic test.
- Include documentation for user-visible behavior and limitations.
- Preserve the original DOCX when testing normalization.

## Tests required

Run before submitting:

```sh
python -m unittest discover -s tests -v
python tools/package_ribbon_assets.py --output dist
zensical build
```

If changing the catalog generator or catalog, regenerate from the pinned upstream files and confirm the checked-in JSON matches. If changing pagination, tables, or math, update the DOCX fixtures and assert the relevant Pandoc/BBX output, not only the Word appearance.

Changes to RibbonX/VBA also need a manual desktop Word check where possible. Record the Word version and observed behavior in the pull request.

## Pull request checklist

- [ ] The change has a clear problem statement and scope.
- [ ] Tests pass locally or known environment blockers are explained.
- [ ] New behavior and limitations are documented.
- [ ] No credentials, personal data, or confidential documents are included.
- [ ] Generated files are reproducible from checked-in source.
- [ ] Accessibility and braille reading order have been considered.
- [ ] The PR does not overstate end-to-end validation.

## Review expectations

Reviewers should examine the DOCX structure and importer output for interoperability changes. A visually correct Word screenshot is not sufficient evidence. Prefer small synthetic fixtures and explicit assertions over broad, opaque test documents.
