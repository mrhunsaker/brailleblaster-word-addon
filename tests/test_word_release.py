from __future__ import annotations
import tempfile, unittest, zipfile
from pathlib import Path
from tools import build_word_release as builder

class WordReleasePackageTests(unittest.TestCase):
    def test_macro_enabled_template_and_document(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); ribbon=b'<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"/>'
            original=builder.ROOT
            try:
                builder.ROOT=root; (root/"ribbon").mkdir(); (root/"ribbon/customUI.xml").write_bytes(ribbon)
                vba=builder.OLE_SIGNATURE+b"\0"*8192
                cases=[("template","sample.dotm","application/vnd.ms-word.template.macroEnabledTemplate.main+xml"),("document","sample.docm","application/vnd.ms-word.document.macroEnabled.main+xml")]
                for kind,name,expected in cases:
                    out=root/name; builder.make_macro_package(builder.base_docx("Fixture",kind=="document"),vba,ribbon,out,kind)
                    with zipfile.ZipFile(out) as z:
                        self.assertIn(expected,z.read("[Content_Types].xml").decode())
                        self.assertEqual(z.read("word/vbaProject.bin")[:8],builder.OLE_SIGNATURE)
                        self.assertEqual(z.read("customUI/customUI.xml"),ribbon)
            finally: builder.ROOT=original

    def test_rejects_non_ole_vba_payload(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"bad.bin"; path.write_bytes(b"not a VBA project")
            with self.assertRaises(ValueError): builder.read_vba_project(path)

if __name__=="__main__": unittest.main()
