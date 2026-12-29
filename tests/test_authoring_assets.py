import json
import pathlib
import re
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn as docx_qn

from tools.normalize_docx_tables import normalize_package, normalize_xml, qn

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
        items = [item for item in ribbon.iter() if item.tag.endswith("item")]
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        numeric = {item.attrib["label"] for item in items if item.attrib["id"].startswith("i")}
        self.assertEqual(numeric, set(catalog["numericIndentStyles"]))
        family_ids = {item.attrib["id"] for item in items if item.attrib["id"].startswith("fam_")}
        expected_family_ids = {
            "fam_" + name.replace("-", "_")
            for names in catalog["prefixedIndentFamilies"].values()
            for name in names
        }
        self.assertEqual(family_ids, expected_family_ids)
        semantic_ids = {item.attrib["id"] for item in items if item.attrib["id"].startswith("sem_")}
        self.assertEqual(len(semantic_ids), len(catalog["semanticStyles"]))
        self.assertEqual(len(catalog["semanticStyles"]), 90)
        self.assertNotIn("Stage Directions Prose 5-5", catalog["semanticStyles"])
        self.assertNotIn("Stage Directions Prose 7-5", catalog["semanticStyles"])
        semantic_items = [
            (int(item.attrib["id"].removeprefix("sem_")), item.attrib["label"])
            for item in items if item.attrib["id"].startswith("sem_")
        ]
        self.assertEqual(
            semantic_items,
            list(enumerate(catalog["semanticStyles"])),
        )


    def test_every_ribbon_callback_is_defined_in_vba(self):
        ribbon = ET.parse(ROOT / "ribbon/customUI.xml").getroot()
        vba = (ROOT / "vba/modules/RibbonCallbacks.bas").read_text(encoding="utf-8")
        callbacks = set()
        for node in ribbon.iter():
            for attribute in ("onLoad", "onAction", "getEnabled", "getVisible", "getImage"):
                callback = node.attrib.get(attribute)
                if callback:
                    callbacks.add(callback)
        defined = set(re.findall(r"^Public (?:Sub|Function) (\w+)\(", vba, flags=re.MULTILINE))
        self.assertTrue(callbacks)
        self.assertTrue(callbacks.issubset(defined), callbacks - defined)

    def test_ribbon_style_callbacks_match_catalog_exactly(self):
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        vba = (ROOT / "vba/modules/RibbonCallbacks.bas").read_text(encoding="utf-8")
        numeric_map = dict(re.findall(r'Case "(i\d+)": BBIndentName = "([^"]+)"', vba))
        expected_numeric_map = {
            "i" + name.replace("-", ""): name
            for name in catalog["numericIndentStyles"]
        }
        self.assertEqual(numeric_map, expected_numeric_map)
        semantic_map = {
            int(index): name
            for index, name in re.findall(r'Case (\d+): BBSemanticStyle = "([^"]+)"', vba)
        }
        self.assertEqual(
            [semantic_map[index] for index in range(len(semantic_map))],
            catalog["semanticStyles"],
        )


    def test_page_break_authoring_contract_emits_native_word_break(self):
        document = Document()
        if "BB Page Break First Paragraph" not in document.styles:
            document.styles.add_style("BB Page Break First Paragraph", WD_STYLE_TYPE.PARAGRAPH)
        document.add_paragraph("Before")
        paragraph = document.add_paragraph("After")
        paragraph.style = "BB Page Break First Paragraph"
        run = paragraph.add_run()
        page_break = OxmlElement("w:br")
        page_break.set(docx_qn("w:type"), "page")
        run._r.append(page_break)
        with tempfile.TemporaryDirectory() as directory:
            path = pathlib.Path(directory) / "page-break.docx"
            document.save(path)
            with zipfile.ZipFile(path) as package:
                xml = package.read("word/document.xml")
        root = ET.fromstring(xml)
        breaks = root.findall(".//" + qn("br"))
        self.assertEqual(len(breaks), 1)
        self.assertEqual(breaks[0].get(qn("type")), "page")
        styles = root.findall(".//" + qn("pStyle"))
        self.assertTrue(any(item.get(qn("val")) == "BBPageBreakFirstParagraph" for item in styles))

    def test_explicit_page_marker_styles_are_declared(self):
        catalog = json.loads((ROOT / "catalog/style-catalog.json").read_text(encoding="utf-8"))
        self.assertEqual(
            set(catalog["requiredAddonStyles"]),
            {"BB Page Break First Paragraph", "BB Print Page Number", "BB Reference Page Number"},
        )


    def test_page_marker_vba_uses_literal_label_without_private_prefix(self):
        vba = (ROOT / "vba/modules/RibbonCallbacks.bas").read_text(encoding="utf-8")
        self.assertIn('markerText = Trim$(pageValue)', vba)
        self.assertIn('BBIsValidPageLabel(p.Range.Text)', vba)
        self.assertIn('If CStr(p.Style) <> "BB Page Break First Paragraph" Then', vba)
        self.assertNotIn('p.Next.Style', vba)
        self.assertIn('If Not BBIsValidPageLabel(pageValue) Then', vba)
        self.assertGreaterEqual(vba.count('Selection.StoryType <> wdMainTextStory'), 2)
        self.assertGreaterEqual(vba.count('Selection.Information(wdWithInTable)'), 2)
        self.assertIn('BBTableRowCount(tbl)', vba)
        self.assertIn('BBTableIsUniform(tbl)', vba)
        self.assertIn('unavailable (vertically merged cells)', vba)
        self.assertLess(vba.index('Set pageStyle = ActiveDocument.Styles("BB Page Break First Paragraph")'),
                        vba.index('Selection.InsertBreak Type:=wdPageBreak'))
        self.assertLess(vba.index('Set markerStyle = ActiveDocument.Styles(styleName)'),
                        vba.index('ActiveDocument.Range(insertAt, insertAt).InsertBefore'))
        self.assertNotIn('[BB-PRINT-PAGE:', vba)
        self.assertNotIn('[BB-REFERENCE-PAGE:', vba)

    def test_style_generator_parses_attributed_styles_and_keeps_addon_styles(self):
        with tempfile.TemporaryDirectory() as directory:
            temp = pathlib.Path(directory)
            xml = temp / "styles.xml"
            properties = temp / "names.properties"
            output = temp / "catalog.json"
            xml.write_text(
                '<styleDefinitions>'
                '<!-- <style><id>disabled</id><name>Disabled Style</name></style> -->'
                '<style baseStyle="List Item"><id>list/l1-3</id><name>L1-3</name><indent>2</indent></style>'
                '<style><id>body</id><name>Body Text</name></style>'
                '<style><id>plain</id><name>1-3</name></style>'
                '</styleDefinitions>',
                encoding="utf-8",
            )
            properties.write_text("L1-3=List 1" + chr(10), encoding="utf-8")
            subprocess.run(
                [
                    "python", str(ROOT / "tools/generate_style_catalog.py"),
                    "--style-defs", str(xml),
                    "--friendly-names", str(properties),
                    "--output", str(output),
                    "--source-commit", "test-commit",
                ],
                check=True,
                capture_output=True,
                text=True,
            )
            generated = json.loads(output.read_text(encoding="utf-8"))
        self.assertEqual(generated["source"]["commit"], "test-commit")
        self.assertEqual(generated["prefixedIndentFamilies"]["L"], ["L1-3"])
        self.assertEqual(generated["numericIndentStyles"], ["1-3"])
        self.assertEqual(generated["friendlyNames"]["L1-3"], "List 1")
        self.assertNotIn("Disabled Style", generated["semanticStyles"])
        self.assertEqual(
            generated["requiredAddonStyles"],
            ["BB Page Break First Paragraph", "BB Print Page Number", "BB Reference Page Number"],
        )


class TableNormalizationTests(unittest.TestCase):
    def test_horizontal_and_vertical_merges_are_removed_and_grid_is_rectangular(self):
        xml = f"""<w:document xmlns:w="{qn('document')[1:].split('}')[0]}">
          <w:body><w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>merged heading</w:t></w:r></w:p></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>vertical start</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>
          </w:tbl></w:body></w:document>"""
        output, report = normalize_xml(xml.encode("utf-8"), "word/document.xml")
        root = ET.fromstring(output)
        rows = root.findall(".//" + qn("tr"))
        self.assertEqual([len(row.findall(qn("tc"))) for row in rows], [2, 2, 2])
        self.assertFalse(list(root.iter(qn("gridSpan"))))
        self.assertFalse(list(root.iter(qn("vMerge"))))
        self.assertFalse(list(rows[0].iter(qn("tcW"))),
                         "Expanded cells must use tblGrid widths, not duplicate merged-cell widths")
        self.assertTrue(any("merged heading" in (node.text or "") for node in root.iter(qn("t"))))
        self.assertGreaterEqual(len(report), 3)



    def test_namespace_declarations_referenced_by_mc_ignorable_survive(self):
        xml = b'''<?xml version="1.0" encoding="UTF-8"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                    xmlns:w14="urn:word-2010" xmlns:w15="urn:word-2012"
                    mc:Ignorable="w14 w15">
          <w:body><w:tbl><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>
            <w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr>
          </w:tbl></w:body>
        </w:document>'''
        output, _ = normalize_xml(xml, "word/document.xml")
        ET.fromstring(output)
        self.assertIn(b'xmlns:w15="urn:word-2012"', output)
        self.assertIn(b'mc:Ignorable="w14 w15"', output)

    def test_sparse_row_grid_before_and_after_are_expanded_even_without_cells(self):
        xml = f"""<w:document xmlns:w="{qn('document')[1:].split('}')[0]}">
          <w:body><w:tbl><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>
            <w:tr><w:trPr><w:gridBefore w:val="2"/><w:gridAfter w:val="2"/></w:trPr></w:tr>
            <w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>
          </w:tbl></w:body></w:document>"""
        output, _ = normalize_xml(xml.encode("utf-8"), "word/document.xml")
        root = ET.fromstring(output)
        rows = root.findall(".//" + qn("tr"))
        self.assertEqual([len(row.findall(qn("tc"))) for row in rows], [4, 4])


    def test_package_failure_does_not_leave_partial_output(self):
        with tempfile.TemporaryDirectory() as directory:
            root = pathlib.Path(directory)
            source = root / "broken.docx"
            output = root / "normalized.docx"
            with zipfile.ZipFile(source, "w") as package:
                package.writestr("word/document.xml", b"<w:document")
            with self.assertRaises(ET.ParseError):
                normalize_package(source, output)
            self.assertFalse(output.exists())
            self.assertEqual(
                sorted(path.name for path in root.iterdir()),
                ["broken.docx"],
            )

    def test_package_normalizer_rejects_same_source_and_destination(self):
        with tempfile.TemporaryDirectory() as directory:
            source = pathlib.Path(directory) / "source.docx"
            with zipfile.ZipFile(source, "w") as package:
                package.writestr("word/document.xml", b"<w:document/>")
            with self.assertRaises(ValueError):
                normalize_package(source, source)


    def test_invalid_grid_span_or_offsets_are_rejected(self):
        namespace = qn("document")[1:].split("}")[0]
        fixtures = (
            f'<w:document xmlns:w="{namespace}"><w:body><w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="0"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl></w:body></w:document>',
            f'<w:document xmlns:w="{namespace}"><w:body><w:tbl><w:tr><w:trPr><w:gridBefore w:val="-1"/></w:trPr></w:tr></w:tbl></w:body></w:document>',
            f'<w:document xmlns:w="{namespace}"><w:body><w:tbl><w:tr><w:trPr><w:gridAfter w:val="bad"/></w:trPr></w:tr></w:tbl></w:body></w:document>',
        )
        for xml in fixtures:
            with self.subTest(xml=xml):
                with self.assertRaises(ValueError):
                    normalize_xml(xml.encode("utf-8"), "word/document.xml")

    def test_nested_tables_are_rejected(self):
        xml = f"""<w:document xmlns:w="{qn('document')[1:].split('}')[0]}">
          <w:body><w:tbl><w:tr><w:tc><w:p/><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl></w:body></w:document>"""
        with self.assertRaises(ValueError):
            normalize_xml(xml.encode("utf-8"), "word/document.xml")


if __name__ == "__main__":
    unittest.main()
