import json
import pathlib
import unittest
import xml.etree.ElementTree as ET

from tools.normalize_docx_tables import normalize_xml, qn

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


class TableNormalizationTests(unittest.TestCase):
    def test_horizontal_and_vertical_merges_are_removed_and_grid_is_rectangular(self):
        xml = f"""<w:document xmlns:w="{qn('document')[1:].split('}')[0]}">
          <w:body><w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>merged heading</w:t></w:r></w:p></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>vertical start</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>
          </w:tbl></w:body></w:document>"""
        output, report = normalize_xml(xml.encode("utf-8"), "word/document.xml")
        root = ET.fromstring(output)
        rows = root.findall(".//" + qn("tr"))
        self.assertEqual([len(row.findall(qn("tc"))) for row in rows], [2, 2, 2])
        self.assertFalse(list(root.iter(qn("gridSpan"))))
        self.assertFalse(list(root.iter(qn("vMerge"))))
        self.assertTrue(any("merged heading" in (node.text or "") for node in root.iter(qn("t"))))
        self.assertGreaterEqual(len(report), 3)

    def test_nested_tables_are_rejected(self):
        xml = f"""<w:document xmlns:w="{qn('document')[1:].split('}')[0]}">
          <w:body><w:tbl><w:tr><w:tc><w:p/><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl></w:body></w:document>"""
        with self.assertRaises(ValueError):
            normalize_xml(xml.encode("utf-8"), "word/document.xml")


if __name__ == "__main__":
    unittest.main()
