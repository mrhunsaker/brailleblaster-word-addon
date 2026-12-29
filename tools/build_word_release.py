from __future__ import annotations
import argparse, hashlib, io, json, os, subprocess, sys, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CUSTOM_UI_REL = "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"
VBA_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"

def read_vba_project(path: Path) -> bytes:
    data = path.read_bytes()
    if not data.startswith(OLE_SIGNATURE) or len(data) < 4096:
        raise ValueError("vbaProject.bin is not a plausible OLE Compound File.")
    return data

def base_docx(title: str, starter: bool) -> bytes:
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = 914400
    sec.left_margin = 1143000
    sec.right_margin = 914400
    doc.core_properties.title = title
    doc.core_properties.subject = "BrailleBlaster Word authoring starter"
    doc.core_properties.author = "BrailleBlaster Word Add-in"
    if starter:
        doc.add_heading("BrailleBlaster authoring document", level=1)
        doc.add_paragraph("Replace this starter content with the document you are preparing for Pandoc 3 and BrailleBlaster. Apply the exact paragraph styles supplied by your validated authoring template.")
        doc.add_paragraph("Before import, run the compatibility preflight and review pagination, page labels, tables, and native Word equations.")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def make_macro_package(docx_bytes: bytes, vba: bytes, ribbon: bytes, output: Path, kind: str) -> None:
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as src:
        parts = {n: src.read(n) for n in src.namelist()}
    ct = ET.fromstring(parts["[Content_Types].xml"])
    main_type = ("application/vnd.ms-word.document.macroEnabled.main+xml" if kind == "document"
                 else "application/vnd.ms-word.template.macroEnabledTemplate.main+xml")
    for node in ct:
        if node.tag == f"{{{CT_NS}}}Override" and node.attrib.get("PartName") == "/word/document.xml":
            node.attrib["ContentType"] = main_type
    ET.SubElement(ct, f"{{{CT_NS}}}Override", {"PartName":"/word/vbaProject.bin","ContentType":"application/vnd.ms-office.vbaProject"})
    ET.SubElement(ct, f"{{{CT_NS}}}Override", {"PartName":"/customUI/customUI.xml","ContentType":"application/vnd.ms-office.customUI+xml"})
    parts["[Content_Types].xml"] = ET.tostring(ct, encoding="utf-8", xml_declaration=True)
    root = ET.fromstring(parts["_rels/.rels"])
    ET.SubElement(root, f"{{{REL_NS}}}Relationship", {"Id":"rIdBrailleBlasterCustomUI","Type":CUSTOM_UI_REL,"Target":"customUI/customUI.xml"})
    parts["_rels/.rels"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    relpath = "word/_rels/document.xml.rels"
    rels = ET.fromstring(parts[relpath])
    ET.SubElement(rels, f"{{{REL_NS}}}Relationship", {"Id":"rIdBrailleBlasterVbaProject","Type":VBA_REL,"Target":"vbaProject.bin"})
    parts[relpath] = ET.tostring(rels, encoding="utf-8", xml_declaration=True)
    parts["word/vbaProject.bin"] = vba
    parts["customUI/customUI.xml"] = ribbon
    output.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as dst:
        for name, data in sorted(parts.items()):
            dst.writestr(name, data)
    verify_package(output, kind, ribbon)

def verify_package(path: Path, kind: str, ribbon: bytes) -> None:
    with zipfile.ZipFile(path) as z:
        required = {"[Content_Types].xml","_rels/.rels","word/document.xml","word/_rels/document.xml.rels","word/vbaProject.bin","customUI/customUI.xml"}
        missing = required - set(z.namelist())
        if missing: raise ValueError(f"Missing package parts: {sorted(missing)}")
        if not z.read("word/vbaProject.bin").startswith(OLE_SIGNATURE): raise ValueError("Invalid VBA project signature.")
        if z.read("customUI/customUI.xml").strip() != ribbon.strip(): raise ValueError("RibbonX payload mismatch.")
        ct = ET.fromstring(z.read("[Content_Types].xml"))
        expected = ("application/vnd.ms-word.document.macroEnabled.main+xml" if kind == "document"
                    else "application/vnd.ms-word.template.macroEnabledTemplate.main+xml")
        if not any(n.tag == f"{{{CT_NS}}}Override" and n.attrib.get("PartName")=="/word/document.xml" and n.attrib.get("ContentType")==expected for n in ct):
            raise ValueError("Incorrect Word main-part content type.")

def main() -> None:
    p = argparse.ArgumentParser()
    p.add_argument("--vba-project", type=Path, required=True)
    p.add_argument("--output", type=Path, default=ROOT/"dist")
    p.add_argument("--version", default=os.environ.get("GITHUB_REF_NAME","development"))
    a = p.parse_args()
    vba = read_vba_project(a.vba_project)
    ribbon = (ROOT/"ribbon/customUI.xml").read_bytes()
    a.output.mkdir(parents=True, exist_ok=True)
    dotm, docm = a.output/"BrailleBlasterAuthoring.dotm", a.output/"BrailleBlasterStarter.docm"
    make_macro_package(base_docx("BrailleBlaster Authoring Template",False),vba,ribbon,dotm,"template")
    make_macro_package(base_docx("BrailleBlaster Starter Document",True),vba,ribbon,docm,"document")
    icons = a.output/"BrailleBlasterRibbonIcons"
    subprocess.run([sys.executable,str(ROOT/"tools/build_ribbon_icons.py"),"--output",str(icons)],check=True)
    icons_zip = a.output/"BrailleBlasterRibbonIcons.zip"
    with zipfile.ZipFile(icons_zip,"w",zipfile.ZIP_DEFLATED) as z:
        for f in sorted(icons.glob("*.bmp")): z.write(f,f"BrailleBlasterRibbonIcons/{f.name}")
    bundle = a.output/f"BrailleBlasterWordRelease-{a.version}.zip"
    with zipfile.ZipFile(bundle,"w",zipfile.ZIP_DEFLATED) as z:
        z.write(dotm,dotm.name); z.write(docm,docm.name)
        for f in sorted(icons.glob("*.bmp")): z.write(f,f"BrailleBlasterRibbonIcons/{f.name}")
        z.writestr("INSTALL.txt","Extract all files together. Keep BrailleBlasterRibbonIcons beside both Word files.\nThe VBA project and RibbonX are embedded in both files.\nFollow your organization's macro-security policy.\nThe template shell does not certify BANA style formatting or end-to-end BrailleBlaster compatibility.\n")
    manifest = {"version":a.version,"artifacts":[dotm.name,docm.name,icons_zip.name,bundle.name],"vba_project_sha256":hashlib.sha256(vba).hexdigest()}
    mf = a.output/"release-manifest.json"; mf.write_text(json.dumps(manifest,indent=2)+"\n",encoding="utf-8")
    files = [dotm,docm,icons_zip,bundle,mf]
    (a.output/"SHA256SUMS.txt").write_text("".join(f"{hashlib.sha256(f.read_bytes()).hexdigest()}  {f.name}\n" for f in files),encoding="utf-8")

if __name__ == "__main__": main()
