# Automated Word release artifacts

A version tag such as v1.0.0 starts the Windows GitHub Actions release workflow. The runner builds:

- BrailleBlasterAuthoring.dotm: a macro-enabled Word template.
- BrailleBlasterStarter.docm: a macro-enabled starter document.
- BrailleBlasterRibbonIcons.zip: the five generated black-on-pink BMP icons.
- A versioned ZIP containing both Word files, the icon folder, and install notes.
- A release manifest and SHA-256 checksums.

## One-time prerequisite: approved VBA project

RibbonX XML and .bas source are not executable VBA. Word requires a compiled OLE VBA project stream named vbaProject.bin. This repository does not fabricate one or commit a personal binary.

1. In desktop Word, create a macro-enabled template and import the reviewed vba/modules/RibbonCallbacks.bas module.
2. Add ribbon/customUI.xml with a RibbonX editor and test the callbacks in desktop Word.
3. Extract word/vbaProject.bin from the tested template package.
4. Base64-encode that file and save it as the repository Actions secret WORD_VBA_PROJECT_B64. Do not commit the binary or put it in workflow YAML.
5. Create a version tag to run the release workflow.

The workflow fails before publishing if the secret is missing or the payload does not have the expected OLE Compound File signature. Update the secret whenever the reviewed VBA project changes.

## Validation boundary

The builder embeds the approved VBA project and current RibbonX XML, creates macro-enabled Office Open XML packages, and checks required package parts, content types, and VBA signature. It also builds the icon sidecar and release archive.

These checks do not prove that Word executes every callback or that the add-in passes end-to-end BrailleBlaster import. Open both artifacts in desktop Word on a test machine before production use.

## Template/style boundary

The generated .dotm is a macro-enabled authoring shell, not a fully validated BANA-formatted template. The current catalog is a style-name inventory; authoritative Word style-formatting definitions and desktop Word validation are still required before claiming all 332 styles have correct paragraph properties. The personal bbx.lua customization for print/reference page markers remains a separate late-stage BrailleBlaster integration.

## Using the files

Extract the release ZIP as a unit. Keep BrailleBlasterRibbonIcons in the same directory as the .dotm and .docm because the current VBA image callback loads BMPs from that sibling folder. Follow your organization's macro-security policy; do not lower global macro security settings.
