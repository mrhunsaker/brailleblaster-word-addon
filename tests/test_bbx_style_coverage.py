from __future__ import annotations
import json
import re
import unittest
from tools.generate_bbx_style_map import load_names, render
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BEGIN = "-- BEGIN GENERATED BANA STYLE MAP (tools/generate_bbx_style_map.py)"
END = "-- END GENERATED BANA STYLE MAP"

class BbxBanaStyleMapTests(unittest.TestCase):
    def test_embedded_map_covers_every_active_catalog_style(self):
        source = (ROOT / "bbx/bbx.lua").read_text(encoding="utf-8")
        block = source.split(BEGIN, 1)[1].split(END, 1)[0]
        mapping = dict(re.findall(r'^\s*\["((?:\\.|[^"])*)"\]\s*=\s*"((?:\\.|[^"])*)",\s*$', block, re.M))
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        names = list(catalog["numericIndentStyles"])
        names += [name for family in catalog["prefixedIndentFamilies"].values() for name in family]
        names += list(catalog["semanticStyles"])
        self.assertEqual(len(names), 332)
        self.assertTrue(set(names).issubset(mapping), sorted(set(names) - set(mapping)))
        self.assertEqual(len(mapping), 515)  # 332 canonical names plus 183 Word aliases
        self.assertEqual(mapping["Span"], "Span")
        self.assertEqual(mapping["none"], "none")
        self.assertEqual(mapping["Heading 1"], "Centered Heading")
        self.assertEqual(mapping["List 1"], "L1-3")

    def test_generated_block_is_reproducible_from_catalog_and_aliases(self):
        mapping = load_names(ROOT / "catalog/style-catalog.json",
                             ROOT / "catalog/bana-styles.properties")
        source = (ROOT / "bbx/bbx.lua").read_text(encoding="utf-8")
        block = source.split(BEGIN, 1)[1].split(END, 1)[0]
        expected = render(mapping).split(BEGIN, 1)[1].split(END, 1)[0]
        self.assertEqual(block, expected)

    def test_writer_contains_safe_page_marker_mapping_and_generic_style_path(self):
        source = (ROOT / "bbx/bbx.lua").read_text(encoding="utf-8")
        self.assertIn('customStyle == "BB Print Page Number"', source)
        self.assertIn('customStyle == "BB Reference Page Number"', source)
        self.assertIn("applyBanaStyle(s, customStyle)", source)
        self.assertIn("^[A-Za-z0-9%.%-]+", source)
        self.assertIn('canonical == "DEFAULT" or canonical == "none" or canonical == "Span"', source)

if __name__ == "__main__":
    unittest.main()
