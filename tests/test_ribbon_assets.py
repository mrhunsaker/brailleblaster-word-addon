import pathlib
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image

ROOT = pathlib.Path(__file__).resolve().parents[1]


class RibbonAssetTests(unittest.TestCase):
    def test_custom_image_callback_is_defined_and_mapped(self):
        ribbon = ET.parse(ROOT / "ribbon/customUI.xml").getroot()
        vba = (ROOT / "vba/modules/RibbonCallbacks.bas").read_text(encoding="utf-8")
        buttons = {
            node.attrib["id"]: node.attrib["getImage"]
            for node in ribbon.iter()
            if node.tag.endswith("button") and "getImage" in node.attrib
        }
        expected = {"bbBreak", "bbPrint", "bbReference", "bbTables", "bbPreflight"}
        self.assertEqual(set(buttons), expected)
        self.assertEqual(set(buttons.values()), {"BBGetImage"})
        self.assertRegex(vba, r"(?m)^Public Function BBGetImage\(")
        for control_id in expected:
            self.assertIn(
                f'Case "{control_id}": iconName = "{control_id}.bmp"',
                vba,
            )

    def test_generated_icons_are_black_on_pink_bmps(self):
        with tempfile.TemporaryDirectory() as directory:
            output = pathlib.Path(directory) / "icons"
            subprocess.run(
                [sys.executable, str(ROOT / "tools/build_ribbon_icons.py"),
                 "--output", str(output)],
                check=True,
            )
            expected = {"bbBreak", "bbPrint", "bbReference", "bbTables", "bbPreflight"}
            self.assertEqual({p.stem for p in output.glob("*.bmp")}, expected)
            for path in output.glob("*.bmp"):
                with Image.open(path) as image:
                    self.assertEqual(image.format, "BMP")
                    self.assertEqual(image.size, (96, 96))
                    self.assertEqual(image.mode, "RGB")
                    colors = {color for _, color in image.getcolors(96 * 96)}
                    pink = (244, 167, 200)
                    black = (0, 0, 0)
                    self.assertEqual(colors, {pink, black})
                    # All four corners must be pink, and the solid pink canvas
                    # must remain the dominant field behind the black line art.
                    for point in ((0, 0), (95, 0), (0, 95), (95, 95)):
                        self.assertEqual(image.getpixel(point), pink, f"{path.name}: {point}")
                    pink_pixels = sum(1 for pixel in image.getdata() if pixel == pink)
                    self.assertGreater(pink_pixels, int(96 * 96 * 0.70), path.name)

    def test_source_bundle_contains_ribbon_vba_and_all_icons(self):
        with tempfile.TemporaryDirectory() as directory:
            output = pathlib.Path(directory)
            subprocess.run(
                [sys.executable, str(ROOT / "tools/package_ribbon_assets.py"),
                 "--output", str(output)],
                check=True,
            )
            bundle = output / "BrailleBlasterWordRibbonSourceBundle.zip"
            with zipfile.ZipFile(bundle) as archive:
                names = set(archive.namelist())
            self.assertIn("ribbon/customUI.xml", names)
            self.assertIn("vba/modules/RibbonCallbacks.bas", names)
            self.assertIn("docs/IMPLEMENTATION.md", names)
            self.assertIn("INSTALL.txt", names)
            self.assertEqual(
                {name for name in names if name.startswith("BrailleBlasterRibbonIcons/")},
                {f"BrailleBlasterRibbonIcons/{name}.bmp" for name in
                 ("bbBreak", "bbPrint", "bbReference", "bbTables", "bbPreflight")},
            )


if __name__ == "__main__":
    unittest.main()
