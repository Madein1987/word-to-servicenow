"""Exports locaux du code et aperçu isolé du réseau."""

from html import escape
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from wordml import W

TYPES = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
RELS = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""


def code_word(stream, code):
    ET.register_namespace("w", W[1:-1])
    doc = ET.Element(W + "document")
    body = ET.SubElement(doc, W + "body")
    for line in code.split("\n"):
        para = ET.SubElement(body, W + "p")
        props = ET.SubElement(para, W + "pPr")
        ET.SubElement(props, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "240"})
        run = ET.SubElement(para, W + "r")
        fmt = ET.SubElement(run, W + "rPr")
        ET.SubElement(fmt, W + "rFonts", {W + "ascii": "Consolas", W + "hAnsi": "Consolas"})
        ET.SubElement(fmt, W + "noProof")
        ET.SubElement(fmt, W + "sz", {W + "val": "18"})
        ET.SubElement(run, W + "t", {"{http://www.w3.org/XML/1998/namespace}space": "preserve"}).text = line
    sect = ET.SubElement(body, W + "sectPr")
    ET.SubElement(sect, W + "pgSz", {W + "w": "12240", W + "h": "15840"})
    ET.SubElement(sect, W + "pgMar", {W + k: "960" for k in ("top", "bottom", "left", "right")})
    with ZipFile(stream, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", TYPES)
        archive.writestr("_rels/.rels", RELS)
        archive.writestr("word/document.xml", ET.tostring(doc, encoding="utf-8", xml_declaration=True))


def enregistrer(destination, code, source=None):
    path = Path(destination)
    ext = path.suffix.lower()
    if ext not in {".html", ".txt", ".docx"}:
        raise ValueError("Utilisez une extension .html, .txt ou .docx.")
    if source and (path.resolve() == Path(source).resolve() or path.exists() and os.path.samefile(path, source)):
        raise ValueError("Choisissez un autre nom pour conserver votre Word source.")
    temp = None
    try:
        with NamedTemporaryFile(dir=path.parent, prefix=".conversion-", suffix=".tmp", delete=False) as f:
            temp = Path(f.name)
            if ext == ".docx":
                code_word(f, code)
            else:
                f.write(code.encode("utf-8"))
        os.replace(temp, path)
    finally:
        if temp is not None:
            temp.unlink(missing_ok=True)


def apercu_html(code, titre):
    # Le fragment exporté conserve ses liens et les URL d’icônes du référentiel.
    # Seule la copie d’aperçu rend les liens inertes et remplace les icônes.
    body = re.sub(r'<a href="[^"]*" target="_blank" rel="noopener">', '<a role="link" aria-disabled="true">', code)
    body = re.sub(r'<img\b[^>]*>', '<span class="icone" aria-hidden="true">!</span>', body)
    return f"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{escape(titre)} — Aperçu local</title>
<style>
* {{box-sizing:border-box}} body {{margin:0;background:#f4f5f0;color:#1b302d;font:16px/1.55 'Segoe UI',sans-serif}}
header {{padding:18px max(5vw,24px);background:#153b36;color:white}} header b {{margin-right:20px}}
main {{max-width:980px;margin:32px auto;padding:clamp(20px,5vw,60px);background:white;border:1px solid #dbe3db;border-radius:12px;overflow-x:auto}}
main > :first-child {{margin-top:0}} summary {{cursor:pointer}} details {{margin:10px 0}}
a[role=link] {{color:#075e93;text-decoration:underline}} .icone {{display:inline-grid;place-items:center;flex:0 0 16px;height:16px;margin:8px;border:1px solid;border-radius:50%;font:bold 12px/1 sans-serif}}
</style></head><body><header><b>Aperçu local</b>{escape(titre)}</header><main>{body}</main></body></html>"""
