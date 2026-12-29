from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=ROOT / "dist")
    args = parser.parse_args()
    output = args.output
    icons = output / "BrailleBlasterRibbonIcons"
    output.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [sys.executable, str(ROOT / "tools/build_ribbon_icons.py"), "--output", str(icons)],
        check=True,
    )
    bundle = output / "BrailleBlasterWordRibbonSourceBundle.zip"
    install = (
        "BrailleBlaster Word Ribbon source bundle\n"
        "========================================\n\n"
        "1. Import vba/modules/RibbonCallbacks.bas into the Word VBA project.\n"
        "2. Add ribbon/customUI.xml to the .dotm using a RibbonX editor.\n"
        "3. Copy BrailleBlasterRibbonIcons beside the .dotm file.\n"
        "4. Reopen Word. Buttons load black-on-pink BMP icons through BBGetImage.\n"
        "5. Run the Word-side checks described in docs/IMPLEMENTATION.md.\n\n"
        "This is source and image assets, not a compiled .dotm/.dotx file.\n"
    )
    with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.write(ROOT / "ribbon/customUI.xml", "ribbon/customUI.xml")
        archive.write(ROOT / "vba/modules/RibbonCallbacks.bas", "vba/modules/RibbonCallbacks.bas")
        archive.write(ROOT / "docs/IMPLEMENTATION.md", "docs/IMPLEMENTATION.md")
        archive.writestr("INSTALL.txt", install)
        for path in sorted(icons.glob("*.bmp")):
            archive.write(path, f"BrailleBlasterRibbonIcons/{path.name}")


if __name__ == "__main__":
    main()
