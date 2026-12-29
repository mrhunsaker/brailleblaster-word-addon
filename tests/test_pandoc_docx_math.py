"""Integration checks for Word OMML -> Pandoc Math AST conversion."""
from __future__ import annotations

import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

try:
    from docx import Document
    from lxml import etree
    from tools.normalize_docx_tables import normalize_package
except ImportError:  # pragma: no cover - CI installs python-docx
    Document = None
    etree = None
    normalize_package = None


MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _run(tag: str, text: str):
    run = etree.SubElement(tag, f"{{{MATH_NS}}}r")
    node = etree.SubElement(run, f"{{{MATH_NS}}}t")
    node.text = text


def build_omml_fixture(path: Path) -> None:
    doc = Document()
    p = doc.add_paragraph("Fraction: ")
    omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
    fraction = etree.SubElement(omath, f"{{{MATH_NS}}}f")
    numerator = etree.SubElement(fraction, f"{{{MATH_NS}}}num")
    _run(numerator, "1")
    denominator = etree.SubElement(fraction, f"{{{MATH_NS}}}den")
    _run(denominator, "2")

    p = doc.add_paragraph("Square root: ")
    omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
    radical = etree.SubElement(omath, f"{{{MATH_NS}}}rad")
    etree.SubElement(radical, f"{{{MATH_NS}}}deg")
    expression = etree.SubElement(radical, f"{{{MATH_NS}}}e")
    _run(expression, "x")

    p = doc.add_paragraph("Superscript: ")
    omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
    sup = etree.SubElement(omath, f"{{{MATH_NS}}}sSup")
    base = etree.SubElement(sup, f"{{{MATH_NS}}}e")
    _run(base, "x")
    exponent = etree.SubElement(sup, f"{{{MATH_NS}}}sup")
    _run(exponent, "2")
    doc.save(path)


@unittest.skipUnless(shutil.which("pandoc") and Document is not None and etree is not None,
                     "Pandoc 3 and python-docx are required for OMML integration tests")
class PandocOmmlTests(unittest.TestCase):
    def test_fraction_radical_and_superscript_become_math_nodes(self):
        version = subprocess.run(["pandoc", "--version"], check=True, capture_output=True, text=True).stdout
        self.assertRegex(version.splitlines()[0], r"pandoc 3\.")

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "omml-fixture.docx"
            build_omml_fixture(source)
            result = subprocess.run(
                ["pandoc", "-f", "docx+styles+empty_paragraphs", "-t", "json", str(source)],
                check=True, capture_output=True, text=True,
            )
            ast = json.loads(result.stdout)

        math_nodes = []

        def visit(value):
            if isinstance(value, dict):
                if value.get("t") == "Math":
                    math_nodes.append(value["c"][1])
                for child in value.values():
                    visit(child)
            elif isinstance(value, list):
                for child in value:
                    visit(child)

        visit(ast)
        self.assertEqual(len(math_nodes), 3, math_nodes)
        self.assertIn(r"\frac{1}{2}", math_nodes[0])
        self.assertIn(r"\sqrt{x}", math_nodes[1])
        self.assertIn("^{2}", math_nodes[2])



@unittest.skipUnless(shutil.which("pandoc") and Document is not None and etree is not None
                     and normalize_package is not None,
                     "Pandoc 3 and python-docx are required for DOCX table integration tests")
class PandocTableNormalizationTests(unittest.TestCase):
    def test_merged_docx_table_becomes_rectangular_pandoc_table(self):
        doc = Document()
        table = doc.add_table(rows=3, cols=3)
        table.cell(0, 0).text = "horizontal merge"
        table.cell(0, 0).merge(table.cell(0, 1))
        table.cell(1, 2).text = "vertical merge"
        table.cell(1, 2).merge(table.cell(2, 2))

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "merged.docx"
            normalized = Path(directory) / "normalized.docx"
            doc.save(source)
            changes = normalize_package(source, normalized)
            self.assertGreaterEqual(len(changes), 2)
            result = subprocess.run(
                ["pandoc", "-f", "docx+styles+empty_paragraphs", "-t", "json", str(normalized)],
                check=True, capture_output=True, text=True,
            )
            ast = json.loads(result.stdout)

        spans = []

        def visit(value):
            if isinstance(value, list):
                if (len(value) == 5 and isinstance(value[1], dict)
                        and isinstance(value[2], int) and isinstance(value[3], int)
                        and isinstance(value[4], list)):
                    spans.append((value[2], value[3]))
                for child in value:
                    visit(child)
            elif isinstance(value, dict):
                for child in value.values():
                    visit(child)

        visit(ast)
        self.assertTrue(spans, "Pandoc AST did not contain table cells")
        self.assertTrue(all(row_span == 1 and col_span == 1 for row_span, col_span in spans), spans)


@unittest.skipUnless(shutil.which("pandoc") and Document is not None,
                     "Pandoc 3 and python-docx are required for DOCX style integration tests")
class PandocCustomStyleTests(unittest.TestCase):
    def test_print_page_marker_styles_and_labels_survive_as_divs(self):
        doc = Document()
        examples = (
            ("BB Print Page Number", "12"),
            ("BB Print Page Number", "A-3"),
            ("BB Reference Page Number", "xii"),
        )
        for style_name, label in examples:
            if style_name not in doc.styles:
                doc.styles.add_style(style_name, 1)  # WD_STYLE_TYPE.PARAGRAPH
            paragraph = doc.add_paragraph(label)
            paragraph.style = style_name

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "page-markers.docx"
            doc.save(source)
            result = subprocess.run(
                ["pandoc", "-f", "docx+styles+empty_paragraphs", "-t", "json", str(source)],
                check=True, capture_output=True, text=True,
            )
            ast = json.loads(result.stdout)

        markers = []
        for block in ast["blocks"]:
            if block.get("t") != "Div":
                continue
            attributes, children = block["c"]
            custom_style = dict(attributes[2]).get("custom-style")
            if custom_style in {"BB Print Page Number", "BB Reference Page Number"}:
                paragraph_text = "".join(
                    inline["c"] for child in children if child.get("t") == "Para"
                    for inline in child["c"] if inline.get("t") == "Str"
                )
                markers.append((custom_style, paragraph_text))

        self.assertEqual(markers, list(examples))

if __name__ == "__main__":
    unittest.main()
