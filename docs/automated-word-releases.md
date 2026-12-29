# Automated Word release artifacts

## Release naming convention

Use only tags in the form **vYYYY.MM.DD**, with a four-digit year and two-digit month and day. For example, December 29, 2026 is **v2026.12.29**. The release workflow validates this format and rejects other tag names. Use one release tag per release date; do not move a tag after publication.

## What the runner builds

Pushing a valid version tag starts the Windows GitHub Actions workflow. It builds and publishes:

- BrailleBlasterAuthoring.dotm: macro-enabled Word template.
- BrailleBlasterStarter.docm: macro-enabled starter document.
- BrailleBlasterRibbonIcons.zip: five generated black-on-pink BMP icons.
- BrailleBlasterWordRelease-vYYYY.MM.DD.zip: both Word files, the icon folder, and installation notes.
- release-manifest.json and SHA256SUMS.txt.

The .dotm is the reusable template; the .docm is an ordinary starter document with macros. Both embed the approved VBA project and RibbonX XML. Keep the icon sidecar folder beside the Word files because the image callback loads BMPs from that folder.

## One-time prerequisite: create and test the VBA project

RibbonX XML and .bas source are not executable VBA. Word requires a compiled OLE VBA project stream named vbaProject.bin. Do not create a dummy binary, commit the compiled project, or assume the GitHub runner can compile VBA from source.

1. On Windows, open desktop Word and create a blank macro-enabled template (.dotm).
2. Open the VBA editor (Alt+F11), import vba/modules/RibbonCallbacks.bas into the template's VBA project, and resolve any compile errors.
3. Add ribbon/customUI.xml to the template using a RibbonX editor. Save, close, and reopen the template.
4. Generate the icon files with python tools/package_ribbon_assets.py --output dist; copy dist/BrailleBlasterRibbonIcons beside the template.
5. In desktop Word, verify that the Ribbon appears, all five icons load, and every callback works. Test against a disposable document.
6. Save the tested template and extract its word/vbaProject.bin package part. Do not extract a similarly named project from an untested file.
7. Keep a secure local backup and record the extracted binary's SHA-256 digest for change tracking.

## Configure the GitHub Actions secret

The workflow reads the compiled project from a repository Actions secret named WORD_VBA_PROJECT_B64.

PowerShell example (run beside the extracted vbaProject.bin):

~~~powershell
$bytes = [System.IO.File]::ReadAllBytes(".\vbaProject.bin")
$b64 = [Convert]::ToBase64String($bytes)
$b64 | Set-Clipboard
~~~

Then in GitHub:

1. Open repository Settings.
2. Select Secrets and variables → Actions.
3. Select New repository secret.
4. Set the name to exactly WORD_VBA_PROJECT_B64.
5. Paste the base64 value and save.

Do not put the binary or base64 value in the repository, an issue, a pull request, or workflow YAML. Update the secret whenever the reviewed VBA project changes. Restrict who can change repository Actions secrets. The workflow fails before publishing if the secret is missing or does not look like an OLE Compound File.

## Create and push a release tag

First ensure the intended release commit is on main, all required PRs are merged, and CI is green. Then from a local clone:

~~~powershell
git switch main
git pull --ff-only origin main

# Replace this with the actual release date:
$tag = "v2026.12.29"

# Create an annotated tag on the current main commit:
git tag -a $tag -m "BrailleBlaster Word Add-in $tag"

# Push the tag to GitHub; this starts the release workflow:
git push origin $tag
~~~

Use the actual release date. Do not create tags like v1.0.0, 2026.12.29, or v2026-12-29; they do not match the project convention.

## Monitor the build and download the release

1. Open the repository Actions tab.
2. Select Build and publish Word templates and open the run for your tag.
3. If it fails, inspect the failing step. A missing or invalid WORD_VBA_PROJECT_B64 secret is a common first-release configuration issue.
4. When the workflow succeeds, open Releases and select the release named for the tag.
5. Download the .dotm or .docm individually, or download the versioned combined ZIP.
6. Verify downloaded files against SHA256SUMS.txt before installing or distributing them.

PowerShell checksum example:

~~~powershell
Get-FileHash .\BrailleBlasterAuthoring.dotm -Algorithm SHA256
Get-FileHash .\BrailleBlasterStarter.docm -Algorithm SHA256
~~~

Compare the displayed hashes with the corresponding entries in SHA256SUMS.txt.

## Manual workflow dispatch

The workflow also supports Actions → Build and publish Word templates → Run workflow. Enter a version label in exact vYYYY.MM.DD format. This is intended for controlled reruns or troubleshooting; normal releases should be initiated by pushing the annotated tag.

## What the checks prove—and what they do not

The builder embeds the approved VBA project and current RibbonX XML, creates macro-enabled Office Open XML packages, and checks required package parts, content types, and the VBA OLE signature. It also builds the icon sidecar, combined archive, manifest, and checksums.

These checks do not prove that Word executes every callback, that the image sidecar is installed correctly, or that the add-in passes end-to-end BrailleBlaster import. Open both artifacts in desktop Word on a test machine before production use.

## Template/style boundary

The generated .dotm is currently a macro-enabled authoring shell, not a fully validated BANA-formatted template. The style catalog is a style-name inventory; authoritative Word style-formatting definitions and desktop Word validation are still required before claiming all 332 styles have correct paragraph properties. The personal bbx.lua customization for print/reference page markers remains a separate late-stage BrailleBlaster integration.

## Security

Extract the release ZIP as a unit. Keep BrailleBlasterRibbonIcons beside the .dotm and .docm. Follow your organization's macro-security policy; do not lower global macro security settings. Only run macros from a release whose provenance and checksum you have verified.
