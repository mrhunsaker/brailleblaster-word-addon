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
    # Matrix: [a b; c d].
    p = doc.add_paragraph("Matrix: ")
    omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
    matrix = etree.SubElement(omath, f"{{{MATH_NS}}}m")
    for values in (("a", "b"), ("c", "d")):
        row = etree.SubElement(matrix, f"{{{MATH_NS}}}mr")
        for value in values:
            cell = etree.SubElement(row, f"{{{MATH_NS}}}e")
            _run(cell, value)

    # Piecewise/cases expression.
    p = doc.add_paragraph("Cases: ")
    omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
    delimiter = etree.SubElement(omath, f"{{{MATH_NS}}}d")
    dpr = etree.SubElement(delimiter, f"{{{MATH_NS}}}dPr")
    beg = etree.SubElement(dpr, f"{{{MATH_NS}}}begChr")
    beg.set(f"{{{MATH_NS}}}val", "{")
    end = etree.SubElement(dpr, f"{{{MATH_NS}}}endChr")
    end.set(f"{{{MATH_NS}}}val", "")
    cases = etree.SubElement(delimiter, f"{{{MATH_NS}}}e")
    for value in ("x, x>0", "0, x=0"):
        row = etree.SubElement(cases, f"{{{MATH_NS}}}mr")
        cell = etree.SubElement(row, f"{{{MATH_NS}}}e")
        _run(cell, value)

    # Integral and summation operators with lower/upper limits.
    for label, operator in (("Integral: ", "∫"), ("Summation: ", "∑")):
        p = doc.add_paragraph(label)
        omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
        nary = etree.SubElement(omath, f"{{{MATH_NS}}}nary")
        nary_pr = etree.SubElement(nary, f"{{{MATH_NS}}}naryPr")
        chr_node = etree.SubElement(nary_pr, f"{{{MATH_NS}}}chr")
        chr_node.set(f"{{{MATH_NS}}}val", operator)
        sub = etree.SubElement(nary, f"{{{MATH_NS}}}sub")
        _run(sub, "i=1")
        sup = etree.SubElement(nary, f"{{{MATH_NS}}}sup")
        _run(sup, "n")
        expression = etree.SubElement(nary, f"{{{MATH_NS}}}e")
        _run(expression, "x_i")

    # Accent over a Greek symbol.
    p = doc.add_paragraph("Accent and Greek: ")
    omath = etree.SubElement(p._p, f"{{{MATH_NS}}}oMath")
    accent = etree.SubElement(omath, f"{{{MATH_NS}}}acc")
    accent_pr = etree.SubElement(accent, f"{{{MATH_NS}}}accPr")
    chr_node = etree.SubElement(accent_pr, f"{{{MATH_NS}}}chr")
    chr_node.set(f"{{{MATH_NS}}}val", "ˆ")
    expression = etree.SubElement(accent, f"{{{MATH_NS}}}e")
    _run(expression, "α")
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
        self.assertEqual(len(math_nodes), 8, math_nodes)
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


@unittest.skipUnless(
    shutil.which("pandoc") and Document is not None and etree is not None
    and __import__("os").environ.get("BBX_LUA_PATH")
    and __import__("os").environ.get("DOCX_PAGE_BREAK_LUA_PATH"),
    "Set BBX_LUA_PATH and DOCX_PAGE_BREAK_LUA_PATH to a BrailleBlaster checkout",
)
class BrailleBlasterBbxWriterTests(unittest.TestCase):
    """Run the repository BANA-enhanced writer with the pinned page-break filter."""

    def test_print_page_styles_emit_bbx_page_num_blocks(self):
        import os
        from lxml import etree

        writer_path = Path(os.environ["BBX_LUA_PATH"])
        page_break_filter = Path(os.environ["DOCX_PAGE_BREAK_LUA_PATH"])
        original = writer_path.read_text(encoding="utf-8")
        self.assertIn('customStyle == "BB Print Page Number"', original)
        self.assertIn('customStyle == "BB Reference Page Number"', original)

        doc = Document()
        examples = (
            ("BB Print Page Number", "12"),
            ("BB Print Page Number", "A-3"),
            ("BB Reference Page Number", "xii"),
        )
        for index, (style_name, label) in enumerate(examples):
            if style_name not in doc.styles:
                doc.styles.add_style(style_name, 1)
            paragraph = doc.add_paragraph(label)
            paragraph.style = style_name
            if index == 0:
                from docx.enum.text import WD_BREAK
                page_break = doc.add_paragraph()
                page_break.add_run().add_break(WD_BREAK.PAGE)
        doc.add_paragraph("Body after print-page markers")

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "page-markers.docx"
            output = root / "page-markers.bbx"
            doc.save(source)
            # Mirror DocxPageBreaks.markPageBreaks: Pandoc drops native w:br
            # elements, so the importer first replaces them with this marker.
            import re
            import zipfile
            marked_source = root / "page-markers-preprocessed.docx"
            with zipfile.ZipFile(source, "r") as original_docx, zipfile.ZipFile(marked_source, "w") as marked_docx:
                for entry in original_docx.infolist():
                    data = original_docx.read(entry.filename)
                    if entry.filename == "word/document.xml":
                        xml = data.decode("utf-8")
                        xml = re.sub(
                            r'<w:br\b[^>]*\bw:type="page"[^>]*/>',
                            '<w:t>&#xE000;BBPAGEBREAK&#xE000;</w:t>',
                            xml,
                        )
                        data = xml.encode("utf-8")
                    marked_docx.writestr(entry, data)
            result = subprocess.run(
                [
                    "pandoc", "-f", "docx+styles+empty_paragraphs",
                    f"--lua-filter={page_break_filter}", f"--to={writer_path}",
                    f"--output={output}", str(marked_source),
                ],
                check=True, capture_output=True, text=True,
            )
            self.assertTrue(output.exists(), result.stdout + result.stderr)
            tree = etree.parse(str(output))

        ns = {"bb": "http://brailleblaster.org/ns/bb"}
        page_nodes = tree.xpath("//bb:BLOCK[@bb:type='PAGE_NUM']", namespaces=ns)
        self.assertEqual([node.xpath("string(.)") for node in page_nodes], ["12", "A-3", "xii"])
        self.assertEqual(len(tree.xpath("//bb:BLOCK[@bb:type='DEFAULT']", namespaces=ns)), 1)
        breaks = tree.xpath("//*[local-name()='pageBreak']")
        self.assertEqual(len(breaks), 1, etree.tostring(tree, encoding="unicode"))
        document_order = list(tree.getroot().iter())
        self.assertLess(document_order.index(breaks[0]), document_order.index(page_nodes[1]))
        self.assertNotIn("BB Print Page Number", etree.tostring(tree, encoding="unicode"))
        self.assertNotIn("BB Reference Page Number", etree.tostring(tree, encoding="unicode"))


    def test_page_marker_rejects_invalid_label_characters(self):
        import os

        writer_path = Path(os.environ["BBX_LUA_PATH"])
        doc = Document()
        style_name = "BB Print Page Number"
        if style_name not in doc.styles:
            doc.styles.add_style(style_name, 1)
        paragraph = doc.add_paragraph("12/3")
        paragraph.style = style_name
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "invalid-page-marker.docx"
            doc.save(source)
            result = subprocess.run(
                ["pandoc", "-f", "docx+styles+empty_paragraphs",
                 f"--to={writer_path}", str(source)],
                capture_output=True, text=True,
            )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("must contain one plain print-page label", result.stderr)

    def test_bana_prefixed_semantic_and_friendly_styles_emit_overrides(self):
        import os
        from lxml import etree

        writer_path = Path(os.environ["BBX_LUA_PATH"])
        examples = (
            ("L1-3", "L1-3"),
            ("P3-5", "P3-5"),
            ("G5-7", "G5-7"),
            ("E1-9", "E1-9"),
            ("I3-7", "I3-7"),
            ("T7-11", "T7-11"),
            ("Box", "Box"),
            ("Footnote", "Footnote"),
            ("Attribution", "Attribution"),
            ("Displayed Blocked Text", "Displayed Blocked Text"),
            ("List 1", "L1-3"),
            ("Poetry 2a", "P1-5"),
        )
        doc = Document()
        for style_name, _ in examples:
            if style_name not in doc.styles:
                doc.styles.add_style(style_name, 1)
            paragraph = doc.add_paragraph("Style fixture: " + style_name)
            paragraph.style = style_name

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "bana-style-fixture.docx"
            output = Path(directory) / "bana-style-fixture.bbx"
            doc.save(source)
            result = subprocess.run(
                ["pandoc", "-f", "docx+styles+empty_paragraphs",
                 f"--to={writer_path}", f"--output={output}", str(source)],
                check=True, capture_output=True, text=True,
            )
            self.assertTrue(output.exists(), result.stdout + result.stderr)
            tree = etree.parse(str(output))

        ns = {"utd": "http://brailleblaster.org/ns/utd"}
        actual = tree.xpath("//*[@utd:overrideStyle]/@utd:overrideStyle", namespaces=ns)
        for _, expected_style in examples:
            self.assertIn(expected_style, actual, (expected_style, actual))

    def test_omml_equations_reach_bbx_writer_as_mathml(self):
        import os
        from lxml import etree

        writer_path = Path(os.environ["BBX_LUA_PATH"])
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "omml-fixture.docx"
            output = root / "omml-fixture.bbx"
            build_omml_fixture(source)
            env = os.environ.copy()
            env["PANDOCCMD"] = shutil.which("pandoc") or "pandoc"
            result = subprocess.run(
                [
                    "pandoc", "-f", "docx+styles+empty_paragraphs",
                    f"--to={writer_path}", f"--output={output}", str(source),
                ],
                check=True, capture_output=True, text=True, env=env,
            )
            self.assertTrue(output.exists(), result.stdout + result.stderr)
            tree = etree.parse(str(output))

        ns = {
            "bb": "http://brailleblaster.org/ns/bb",
            "m": "http://www.w3.org/1998/Math/MathML",
        }
        math_nodes = tree.xpath("//bb:INLINE[@bb:type='MATHML']", namespaces=ns)
        self.assertEqual(len(math_nodes), 8, etree.tostring(tree, encoding="unicode"))
        self.assertTrue(
            all(node.xpath(".//m:math", namespaces=ns) for node in math_nodes),
            "Every native OMML equation should become MathML in BBX",
        )

if __name__ == "__main__":
    unittest.main()
