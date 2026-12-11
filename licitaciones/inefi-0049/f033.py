"""Llena el formulario oficial SNCC.F.033 (Oferta Económica) publicado por INEFI,
igual que en las ofertas anteriores de LANTANAS: solo se completan los espacios.

Uso desde Python: f033.llenar(plantilla.docx, datos_lote(json), salida.docx)
"""
from __future__ import annotations

import copy
import os
import shutil
import tempfile
import zipfile

import docx

from oferta import INSTITUCION, OFERENTE, PROCESO

FECHA_LARGA = "17 de diciembre de 2026"
FECHA = "17/12/2026"
REPRESENTANTE = "WILTON OSIRIS DÍAZ VALENZUELA"
CALIDAD = "GERENTE"

UNI = ["", "UNO", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE", "DIEZ", "ONCE", "DOCE", "TRECE",
       "CATORCE", "QUINCE", "DIECISÉIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIUNO", "VEINTIDÓS",
       "VEINTITRÉS", "VEINTICUATRO", "VEINTICINCO", "VEINTISÉIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"]
DEC = ["", "", "", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA"]
CEN = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS",
       "OCHOCIENTOS", "NOVECIENTOS"]


def _cientos(n: int) -> str:
    if n == 0:
        return ""
    if n == 100:
        return "CIEN"
    c, r = divmod(n, 100)
    out = CEN[c]
    if r:
        if r < 30:
            t = UNI[r]
        else:
            d, u = divmod(r, 10)
            t = DEC[d] + (f" Y {UNI[u]}" if u else "")
        out = f"{out} {t}".strip()
    return out


def _apocope(t: str) -> str:
    # "UNO" delante de MIL / MILLONES -> "UN"
    if t.endswith("VEINTIUNO"):
        return t[:-9] + "VEINTIÚN"
    if t.endswith("UNO"):
        return t[:-3] + "UN"
    return t


def en_letras(valor: float) -> str:
    entero = int(round(valor * 100)) // 100
    cent = int(round(valor * 100)) % 100
    mill, resto = divmod(entero, 1_000_000)
    miles, unidades = divmod(resto, 1000)
    partes = []
    if mill:
        partes.append("UN MILLÓN" if mill == 1 else f"{_apocope(_miles(mill))} MILLONES")
    if miles:
        partes.append("MIL" if miles == 1 else f"{_apocope(_cientos(miles))} MIL")
    if unidades:
        partes.append(_cientos(unidades))
    txt = " ".join(partes) or "CERO"
    de = " DE" if (mill and not miles and not unidades) else ""
    return f"{txt}{de} PESOS DOMINICANOS CON {cent:02d}/100"


def _miles(n: int) -> str:
    m, r = divmod(n, 1000)
    out = []
    if m:
        out.append("MIL" if m == 1 else f"{_apocope(_cientos(m))} MIL")
    if r:
        out.append(_cientos(r))
    return " ".join(out)


def money(x: float) -> str:
    return f"{x:,.2f}"


def _reemplazos_xml(origen: str, destino: str, cambios: dict[str, str]) -> None:
    zin = zipfile.ZipFile(origen)
    partes = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    xml = partes["word/document.xml"].decode("utf-8")
    for a, b in cambios.items():
        xml = xml.replace(a, b)
    partes["word/document.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in partes.items():
            z.writestr(n, b)


def _texto_celda(celda, texto, alinear=None, negrita=False):
    p = celda.paragraphs[0]
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)
    if p.runs:
        p.runs[0].text = texto
        run = p.runs[0]
    else:
        run = p.add_run(texto)
    run.bold = negrita
    run.font.size = docx.shared.Pt(8)
    p.paragraph_format.space_before = docx.shared.Pt(0)
    p.paragraph_format.space_after = docx.shared.Pt(0)
    for extra in celda.paragraphs[1:]:
        extra._element.getparent().remove(extra._element)
    if alinear is not None:
        p.alignment = alinear


def llenar(plantilla: str, d: dict, salida: str, ejemplar: str = "ORIGINAL") -> str:
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx").name
    _reemplazos_xml(plantilla, tmp, {
        "<w:t>Nombre de</w:t>": f"<w:t>{INSTITUCION}</w:t>",
        "<w:t>l Capitulo y/o</w:t>": "<w:t></w:t>",
        "<w:t xml:space=\"preserve\"> dependencia gubernamental</w:t>": "<w:t></w:t>",
        '<w:rStyle w:val="Textodelmarcadordeposicin"/></w:rPr><w:t>Click here to enter text.</w:t>':
            f'<w:b/><w:sz w:val="20"/></w:rPr><w:t>{PROCESO}</w:t>',
        '<w:rStyle w:val="Style5"/></w:rPr><w:t xml:space="preserve">Seleccione la fecha </w:t>':
            f'<w:rStyle w:val="Style5"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>{FECHA_LARGA}</w:t>',
    })
    doc = docx.Document(tmp)
    R = docx.enum.text.WD_ALIGN_PARAGRAPH.RIGHT
    C = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    for p in doc.paragraphs:
        if p.text.strip().lower().startswith("nombre del oferente"):
            r1 = p.add_run(OFERENTE)
            r1.bold = True
            r1.font.size = docx.shared.Pt(11)
            r2 = p.add_run("\t" + ejemplar)
            r2.bold = True
            r2.font.size = docx.shared.Pt(14)
        elif p.text.startswith("………………nombre y apellido"):
            for r in p.runs[1:]:
                r._element.getparent().remove(r._element)
            p.runs[0].text = (f"{REPRESENTANTE} en calidad de {CALIDAD}, debidamente autorizado para actuar en nombre y "
                              f"representación de {OFERENTE}")
        elif p.text.startswith("Firma ____"):
            p.runs[-1].text = p.runs[-1].text + f"   {FECHA}  (fecha)"
        elif p.text.startswith("……../……../"):
            for r in p.runs[1:]:
                r._element.getparent().remove(r._element)
            p.runs[0].text = "     "
    t = doc.tables[0]
    filas = list(t.rows)
    modelo = filas[1]._tr
    total_tr = filas[-1]._tr
    for f in filas[1:-1]:
        f._tr.getparent().remove(f._tr)

    for h in modelo.iter(docx.oxml.ns.qn("w:trHeight")):
        h.getparent().remove(h)

    def nueva(vals, negrita=False):
        tr = copy.deepcopy(modelo)
        total_tr.addprevious(tr)
        row = docx.table._Row(tr, t)
        for i, v in enumerate(vals):
            _texto_celda(row.cells[i], v, R if i >= 3 else (C if i in (0, 2) else None), negrita)

    partidas = iter(d["partidas"])
    for f in d["filas"]:
        if f["tipo"] == "capitulo":
            nueva([f["item"], f["descripcion"], "", "", "", "", ""], negrita=True)
            continue
        p = next(partidas)
        sin = p["pu_sin_itbis"]
        itb = round(p["pu"] - sin, 2)
        nueva([p["item"], p["descripcion"], p["unidad"], f"{p['cantidad']:,.2f}", money(sin), money(itb), money(p["pu"])])
    nueva(["", "SUB-TOTAL GASTOS DIRECTOS", "", "", "", "", money(d["directo"])], negrita=True)
    for it in d["indirectos_lista"]:
        pct = f"{it['porcentaje'] * 100:g} %" if it["porcentaje"] is not None else "P.A."
        nueva(["", it["nombre"], pct, "", "", "", money(it["monto"] or 0)])
    nueva(["", "SUB-TOTAL GASTOS INDIRECTOS", "", "", "", "", money(d["indirectos"])], negrita=True)
    nueva(["", "TOTAL GENERAL", "", "", "", "", money(d["total"])], negrita=True)
    # celda de total
    celda = docx.table._Row(total_tr, t).cells[0]
    pars = celda.paragraphs
    textos = [f"VALOR TOTAL DE LA OFERTA (LOTE No. {d['lote']} – {d['centro'].upper()}): RD${money(d['total'])}",
              f"Valor total de la oferta en letras: {en_letras(d['total'])} (RD${money(d['total'])})"]
    llenos = [p for p in pars if p.text.strip()]
    for p, txt in zip(llenos, textos):
        for r in p.runs[1:]:
            r._element.getparent().remove(r._element)
        p.runs[0].text = txt
        p.runs[0].bold = True
    os.makedirs(os.path.dirname(salida), exist_ok=True)
    doc.save(salida)
    os.remove(tmp)
    return salida


if __name__ == "__main__":
    for v in (18142394.07, 34510015.01, 8874005.03, 24650017.11, 1000000, 21000000, 101001.5):
        print(v, en_letras(v))
