# Installation and setup

This project currently targets desktop Microsoft Word on Windows. It provides source assets and scripts; it does not provide a signed installer or a compiled Word template.

## Requirements

| Component | Purpose | Notes |
|---|---|---|
| Microsoft Word desktop | Runs the VBA callbacks and Ribbon | The actual Ribbon must be tested in the installed Word version |
| VBA editor | Imports and maintains the callback module | Macro execution may be restricted by organizational policy |
| RibbonX editor | Adds the custom Ribbon XML to a `.dotm` | Use a trusted tool and keep a backup of the template |
| Python 3 | Runs catalog, icon, and DOCX utilities | Use a virtual environment |
| Python packages | `python-docx`, `Pillow` | Required for tests and icon generation |
| Pandoc 3 | DOCX reader and BBX test path | CI installs Pandoc from the runner's package source; production deployments should pin and record the exact tested version |
| BrailleBlaster source/build | Importer and BBX integration reference | CI checks out upstream commit `438c5dfbca274f9150196a5417b8286a4fbdb709` |

## Clone and prepare Python

```sh
git clone https://github.com/mrhunsaker/brailleblaster-word-addon.git
cd brailleblaster-word-addon
git switch feature/authoring-addin-foundation

python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# macOS/Linux:
# source .venv/bin/activate

python -m pip install --upgrade pip
python -m pip install python-docx pillow
```

The feature branch is the current development target described by these docs. After the work is merged, use the repository's chosen stable branch instead.

## Assemble a macro-enabled template

1. Open Word and create a blank document.
2. Save it as `BrailleBlasterAuthoring.dotm` in a controlled working directory.
3. Open the VBA editor and import `vba/modules/RibbonCallbacks.bas`.
4. Open the template package with a trusted RibbonX editor and add `ribbon/customUI.xml` as the custom UI part.
5. Generate the image assets from the repository root:

   ```sh
   python tools/package_ribbon_assets.py --output dist
   ```

6. Copy the generated `dist/BrailleBlasterRibbonIcons` directory beside the `.dotm` file. The callback resolves icon paths relative to `ThisDocument.Path`.
7. Save, close, and reopen Word. Confirm the BrailleBlaster tab appears and each of the five image buttons loads.
8. Run the compatibility preflight and inspect the VBA project for compile errors.
9. Save a separate `.dotx` starter template only after the styles and behavior have been verified.

The ZIP bundle `dist/BrailleBlasterWordRibbonSourceBundle.zip` contains Ribbon XML, VBA source, implementation notes, install instructions, and the five BMP files. It is not a compiled template.

## Macro security

Only enable macros in a template you have reviewed and trust. Do not lower Word's global macro security setting to make this add-in work. Prefer an organization-approved trusted location or code-signing process where applicable. Keep the template and generated icon directory together, and do not distribute a macro-enabled template with unreviewed VBA changes.

## Documentation site

The documentation is written as Markdown with a MkDocs-compatible `mkdocs.yml` configuration and built with Zensical plus the Catppuccin Zensical theme:

```sh
python -m pip install -r requirements-docs.txt
zensical serve
```

Open the local URL printed by Zensical. Build the static site with:

```sh
zensical build
```

The `catppuccin-zensical` package currently targets Zensical. The repository uses the MkDocs configuration format for navigation and Markdown compatibility; use Zensical as the documented site generator rather than assuming the theme package works with a standalone MkDocs installation.

## Verify your environment

```sh
python -m unittest discover -s tests -v
python tools/package_ribbon_assets.py --output dist
```

For the full integration suite, set `BBX_LUA_PATH` and `DOCX_PAGE_BREAK_LUA_PATH` to the corresponding files from the pinned BrailleBlaster checkout, or run the GitHub Actions workflow which provisions them.
