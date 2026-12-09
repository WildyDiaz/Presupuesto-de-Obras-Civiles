"""Convierte un .xlsx/.docx a PDF con LibreOffice y estampa la firma y sello
en la esquina inferior derecha de cada página (LibreOffice no dibuja la imagen
&G del pie de página de Excel).

Uso: python pdf_firma.py archivo.xlsx firma.png [salida.pdf]
"""
from __future__ import annotations

import io
import os
import shutil
import subprocess
import sys
import tempfile

from pypdf import PdfReader, PdfWriter
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas


def a_pdf(origen: str, destino: str) -> str:
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, origen],
                   check=True, capture_output=True, timeout=600)
    pdf = os.path.join(tmp, os.path.splitext(os.path.basename(origen))[0] + ".pdf")
    shutil.move(pdf, destino)
    shutil.rmtree(tmp, ignore_errors=True)
    return destino


def estampar(pdf: str, firma: str, ancho_pt=150.0, margen_x=30.0, margen_y=10.0, centro=False) -> None:
    img = ImageReader(firma)
    iw, ih = img.getSize()
    alto = ancho_pt * ih / iw
    rd = PdfReader(pdf)
    wr = PdfWriter()
    cache = {}
    for pg in rd.pages:
        w, h = float(pg.mediabox.width), float(pg.mediabox.height)
        if (w, h) not in cache:
            buf = io.BytesIO()
            c = canvas.Canvas(buf, pagesize=(w, h))
            x = (w - ancho_pt) / 2 if centro else w - margen_x - ancho_pt
            c.drawImage(img, x, margen_y, ancho_pt, alto, mask="auto")
            c.save()
            cache[(w, h)] = PdfReader(io.BytesIO(buf.getvalue())).pages[0]
        pg.merge_page(cache[(w, h)])
        wr.add_page(pg)
    tmp = pdf + ".tmp"
    with open(tmp, "wb") as fh:
        wr.write(fh)
    os.replace(tmp, pdf)


def rotular(pdf: str, texto: str, x_centro: float, y_desde_arriba: float, pagina: int = 0, tam: float = 10) -> None:
    """Escribe un texto sobre una página (casillas de cuadros de texto agrupados que
    LibreOffice no dibuja, p. ej. el No. de expediente del SNCC.F.033)."""
    rd = PdfReader(pdf)
    wr = PdfWriter()
    for i, pg in enumerate(rd.pages):
        if i == pagina:
            w, h = float(pg.mediabox.width), float(pg.mediabox.height)
            buf = io.BytesIO()
            c = canvas.Canvas(buf, pagesize=(w, h))
            c.setFont("Helvetica-Bold", tam)
            c.drawCentredString(x_centro, h - y_desde_arriba, texto)
            c.save()
            pg.merge_page(PdfReader(io.BytesIO(buf.getvalue())).pages[0])
        wr.add_page(pg)
    tmp = pdf + ".tmp"
    with open(tmp, "wb") as fh:
        wr.write(fh)
    os.replace(tmp, pdf)


def convertir(origen: str, firma: str | None, destino: str | None = None, expediente: str | None = None) -> str:
    destino = destino or os.path.splitext(origen)[0] + ".pdf"
    a_pdf(origen, destino)
    if expediente:
        rotular(destino, expediente, 709, 66)
    if firma:
        if origen.lower().endswith(".docx"):
            estampar(destino, firma, ancho_pt=120.0, margen_y=38.0, centro=True)
        else:
            estampar(destino, firma)
    return destino


if __name__ == "__main__":
    convertir(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
