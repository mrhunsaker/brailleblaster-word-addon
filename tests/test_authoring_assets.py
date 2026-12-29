import json
import pathlib
import unittest
import xml.etree.ElementTree as ET

ROOT = pathlib.Path(__file__).resolve().parents[1]


class AuthoringCatalogTests(unittest.TestCase):
    def test_numeric_indent_catalog_is_exact_and_unique(self):
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        names = catalog["numericIndentStyles"]
        self.assertEqual(len(names), 26)
        self.assertEqual(len(names), len(set(names)))
        self.assertEqual(names[0], "1-1")
        self.assertEqual(names[-1], "11-11")
        for name in names:
            first, runover = map(int, name.split("-"))
            self.assertEqual(first % 2, 1)
            self.assertEqual(runover % 2, 1)
            self.assertLessEqual(first, 11)
            self.assertLessEqual(runover, 11)
            self.assertGreaterEqual(runover, first - 2)

    def test_ribbon_xml_is_well_formed_and_exposes_all_numeric_styles(self):
        ribbon = ET.parse(ROOT / "ribbon/customUI.xml").getroot()
        labels = {item.attrib["label"] for item in ribbon.iter() if item.tag.endswith("item")}
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        self.assertEqual(labels, set(catalog["numericIndentStyles"]))

    def test_explicit_page_marker_styles_are_declared(self):
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        self.assertEqual(
            set(catalog["requiredAddonStyles"]),
            {"BB Page Break First Paragraph", "BB Print Page Number", "BB Reference Page Number"},
        )


if __name__ == "__main__":
    unittest.main()
