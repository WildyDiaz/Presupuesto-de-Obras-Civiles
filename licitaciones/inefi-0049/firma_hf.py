"""Inserta la imagen de firma y sello en el pie de página (&G) de todas las hojas
de un .xlsx ya guardado. openpyxl no escribe imágenes de encabezado/pie, así que
se agrega la parte VML (legacyDrawingHF) directamente en el paquete.

Uso: python firma_hf.py libro.xlsx firma.png
"""
from __future__ import annotations

import re
import shutil
import sys
import tempfile
import zipfile

VML = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{idmap}"/></o:shapelayout>
<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">
<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>
<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>
<v:shape id="RF" o:spid="_x0000_s{spid}" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:{w}pt;height:{h}pt;z-index:1">
<v:imagedata o:relid="rId1" o:title="firma_sello"/><o:lock v:ext="edit" rotation="t"/></v:shape>
</xml>"""

VML_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="../media/sig_hf.png"/></Relationships>')

REL_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DESPUES = ("<picture", "<oleObjects", "<controls", "<webPublishItems", "<tableParts", "<extLst", "</worksheet>")


def insertar(xlsx: str, png: str, ancho_pt: float = 158.7, alto_pt: float = 72.0) -> None:
    zin = zipfile.ZipFile(xlsx)
    partes = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    hojas = sorted((n for n in partes if re.match(r"xl/worksheets/sheet\d+\.xml$", n)),
                   key=lambda n: int(re.findall(r"\d+", n)[-1]))
    for i, hoja in enumerate(hojas, start=1):
        xml = partes[hoja].decode("utf-8")
        xml = re.sub(r"<oddFooter>.*?</oddFooter>", lambda m: m.group(0).replace("_x000a_", "\n"), xml)
        partes[hoja] = xml.encode("utf-8")
        if "&amp;G" not in xml or "legacyDrawingHF" in xml:
            continue
        rid = "rIdHF1"
        tag = f'<legacyDrawingHF xmlns:r="{NS_R}" r:id="{rid}"/>'
        pos = min((xml.find(t) for t in DESPUES if xml.find(t) >= 0))
        xml = xml[:pos] + tag + xml[pos:]
        partes[hoja] = xml.encode("utf-8")
        rels = hoja.replace("worksheets/", "worksheets/_rels/") + ".rels"
        rel = f'<Relationship Id="{rid}" Type="{REL_VML}" Target="../drawings/vmlDrawingHF{i}.vml"/>'
        if rels in partes:
            r = partes[rels].decode("utf-8").replace("</Relationships>", rel + "</Relationships>")
        else:
            r = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns='
                 '"http://schemas.openxmlformats.org/package/2006/relationships">' + rel + "</Relationships>")
        partes[rels] = r.encode("utf-8")
        partes[f"xl/drawings/vmlDrawingHF{i}.vml"] = VML.format(
            idmap=100 + i, spid=102400 + 1024 * i + 1, w=ancho_pt, h=alto_pt).encode("utf-8")
        partes[f"xl/drawings/_rels/vmlDrawingHF{i}.vml.rels"] = VML_RELS.encode("utf-8")
    partes["xl/media/sig_hf.png"] = open(png, "rb").read()
    ct = partes["[Content_Types].xml"].decode("utf-8")
    for ext, typ in (("png", "image/png"), ("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")):
        if f'Extension="{ext}"' not in ct:
            ct = ct.replace("<Default ", f'<Default Extension="{ext}" ContentType="{typ}"/><Default ', 1)
    partes["[Content_Types].xml"] = ct.encode("utf-8")
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx").name
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in partes.items():
            z.writestr(n, b)
    shutil.move(tmp, xlsx)


if __name__ == "__main__":
    insertar(sys.argv[1], sys.argv[2])
