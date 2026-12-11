"""Oferta económica (Sobre B) en el formato de las ofertas anteriores de LANTANAS
(DIE-CCC-LPN-2026-0004), con los datos de INEFI-CCC-CP-2026-0049.

Genera por lote:
  LOTE N - OFERTA ECONOMICA LANTANAS.xlsx
      LISTADO DE PARTIDAS (formulario de la institución llenado) · RESUMEN DE ANÁLISIS ·
      LISTADO DE INSUMOS · MANO DE OBRA · MAQUINARIA · ANÁLISIS DE COSTOS
  LOTE N - ANALISIS DE COSTOS UNITARIOS LANTANAS.xlsx
      ANÁLISIS DE COSTOS · LISTADO DE INSUMOS · MANO DE OBRA · MAQUINARIA

Todas las cifras son fórmulas vivas. Los precios unitarios salen del análisis.

Uso:
  python oferta.py <listado institución .xlsx> --lote 3 --centro "..." --ubicacion "..." \
      --referencia 18400000 --salida DIR [--objetivo 0.986] [--firma firma.png] [--logo logo.jpg]
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import re
from dataclasses import dataclass

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import firma_hf
import listado
from generar import ACCES_PCT, Catalogo, preparar, r2
from precios import EQUIPOS, HERRAMIENTAS, ITBIS, MANO_OBRA, REF_CONSTRUCOSTO

# ------------------------------------------------------------------ datos
OFERENTE = "LANTANAS BUSINESS CORP, S.R.L."
TEL = "Tel. 809-779-7051  ·  lantanabusinesscorp@gmail.com  ·  RNC 1-31-20942-4"
REPRESENTANTE = "Ing. Wilton Osiris Díaz Valenzuela"
PROCESO = "INEFI-CCC-CP-2026-0049"
INSTITUCION = "INSTITUTO NACIONAL DE EDUCACIÓN FÍSICA (INEFI)"
OBJETO = "Adecuación y/o habilitación de instalaciones deportivas en centros educativos a nivel nacional"
FECHA = "17/12/2026"

CARGAS = [
    ("Seguro Familiar de Salud (SFS) – aporte empleador, Ley 87-01", 0.0709),
    ("Seguro de Vejez, Discapacidad y Sobrevivencia (AFP) – aporte empleador, Ley 87-01", 0.0710),
    ("Seguro de Riesgos Laborales (SRL) – construcción", 0.0120),
    ("INFOTEP – 1% de la nómina, Ley 116-80", 0.0100),
    ("Salario de Navidad (regalía pascual) 1/12, Art. 219 C.T.", 0.0833),
    ("Vacaciones proporcionales (contrato por obra < 1 año, Art. 177-180 C.T.)", 0.0333),
]
FM = 1 + sum(p for _, p in CARGAS)

# categoría ConstruCosto de cada oficio (código, descripción en la lista de personal)
OFICIOS = {
    "Maestro de obra": ("HM00001", "Maestro de obra"),
    "Topógrafo": ("HM00002", "Topógrafo (agrimensor de campo)"),
    "Albañil": ("HT10001", "Albañil – trabajador de 1ra categoría"),
    "Varillero": ("HT10002", "Varillero (armador de acero) – trabajador de 1ra categoría"),
    "Carpintero": ("HT10003", "Carpintero de encofrado – trabajador de 1ra categoría"),
    "Plomero": ("HT10004", "Plomero – trabajador de 1ra categoría"),
    "Electricista": ("HT10005", "Electricista – trabajador de 1ra categoría"),
    "Soldador estructurista": ("HT10006", "Soldador estructurista – trabajador de 1ra categoría"),
    "Operador de equipo": ("HT10007", "Operador de equipo pesado – trabajador de 1ra categoría"),
    "Ceramista": ("HT10008", "Colocador de cerámica – trabajador de 1ra categoría"),
    "Pintor": ("HT20001", "Pintor – trabajador de 2da categoría"),
    "Montador / techador": ("HT20002", "Montador de estructura y techo – trabajador de 2da categoría"),
    "Ayudante": ("HA00001", "Ayudante"),
    "Cadenero": ("HP00001", "Peón / cadenero"),
    "Jardinero": ("HP00002", "Peón jardinero"),
}

# ------------------------------------------------------------------ estilos
AZUL = "0070C0"
AZUL_CLARO = "DDEBF7"
F_T1 = Font(name="Arial", size=16, bold=True, color="1F4E79")
F_T2 = Font(name="Arial", size=10, bold=True, color="404040")
F_T3 = Font(name="Arial", size=9, color="595959")
F_LB = Font(name="Arial", size=10, bold=True)
F_LN = Font(name="Arial", size=10)
F_HD = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_CAP = Font(name="Arial", size=11, bold=True, color=AZUL)
F_N = Font(name="Arial", size=10, color="000000")
F_N9 = Font(name="Arial", size=9, color="000000")
F_LINK = Font(name="Arial", size=10, color="008000")
F_TOT = Font(name="Arial", size=10, bold=True, color="000000")
FILL_AZ = PatternFill("solid", fgColor=AZUL)
FILL_CL = PatternFill("solid", fgColor=AZUL_CLARO)
FILL_FM = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="000000")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MED = Side(style="medium", color="000000")
MONEY = "#,##0.00"
RD = "[$RD$-1C0A]#,##0.00"
Q4 = "#,##0.0000"
CENTRO = Alignment(horizontal="center", vertical="center", wrap_text=True)
IZQ = Alignment(horizontal="left", vertical="center", wrap_text=True)

T_ROM = "Times New Roman"


# ------------------------------------------------------------------ modelo de precios
@dataclass
class Precios:
    fm: float      # factor sobre materiales y equipos (precio puesto en obra)
    fmo: float     # factor sobre el jornal básico


def codigo_insumo(clave: str) -> str:
    if clave in REF_CONSTRUCOSTO:
        return REF_CONSTRUCOSTO[clave]
    if re.match(r"^S\d{3}$", clave):
        return "SC" + clave[1:].zfill(5)
    return "LB" + clave


def tabla_precios(cat: Catalogo, pr: Precios):
    con_itbis = {k: r2(it.base * (1 + pr.fm) * (1 + ITBIS)) for k, it in cat.items.items()}
    basico = {o: r2(b * (1 + pr.fmo)) for o, b in MANO_OBRA.items()}
    final = {o: r2(basico[o] * (1 + (FM - 1) * 1)) for o in MANO_OBRA}
    return con_itbis, basico, final


def ordenar_lineas(p):
    orden = {"M": 0, "A": 1, "E": 2, "O": 3}
    return sorted(p.lineas, key=lambda x: orden[x[0]])


def redondear_cantidades(partidas):
    for p in partidas:
        p.lineas = [(g, k, round(q, 4) if g != "A" else q) for g, k, q in ordenar_lineas(p)]


def pu_partida(p, con_itbis, final) -> float:
    mat = eq = mo = 0.0
    for g, k, q in p.lineas:
        if g == "M":
            mat += q * con_itbis[k]
        elif g == "A":
            mat += q * mat / 100
        elif g == "E":
            eq += q * con_itbis[k]
        else:
            mo += q * final[k]
    her = HERRAMIENTAS * 100 * mo / 100 if mo else 0.0
    return r2(mat + eq + mo + her)


def pu_sin_itbis(p, con_itbis, final) -> float:
    """Columna P.U. SIN ITBIS del análisis (suma de J), igual que en Excel."""
    mat_l = mat_s = otros = mo = 0.0
    for g, k, q in p.lineas:
        if g in ("M", "E"):
            s = r2(con_itbis[k] / (1 + ITBIS))
            if g == "M":
                mat_l += q * con_itbis[k]
                mat_s += q * s
            else:
                otros += q * s
        elif g == "A":
            i = mat_l / 100
            mat_l += q * i
            mat_s += q * (i / 1.18)
        else:
            mo += q * final[k]
    her = (HERRAMIENTAS * 100 * (mo / 100)) / 1.18 if mo else 0.0
    return mat_s + otros + mo + her


def es_itbis(nombre: str) -> bool:
    return "ITBIS" in nombre.upper()


def es_dt(nombre: str) -> bool:
    n = nombre.upper()
    return "DIRECC" in n or "RESPONSABILIDAD" in n


def totales(partidas, lst, cat, pr, extras):
    con_itbis, _, final = tabla_precios(cat, pr)
    for p in partidas:
        p.pu = pu_partida(p, con_itbis, final)
    directo = r2(sum(r2(p.fila.cantidad * p.pu) for p in partidas))
    montos = {}
    dt = 0.0
    for it in lst.indirectos:
        if it.porcentaje is not None and not es_itbis(it.nombre):
            montos[it.fila] = r2(directo * it.porcentaje)
            if es_dt(it.nombre) and not dt:
                dt = montos[it.fila]
        elif it.porcentaje is None:
            montos[it.fila] = extras.get(it.nombre, it.monto or 0.0)
    for it in lst.indirectos:
        if es_itbis(it.nombre):
            montos[it.fila] = r2(dt * it.porcentaje)
    indirectos = r2(sum(montos.values()))
    return directo, indirectos, r2(directo + indirectos), montos


def calibrar(partidas, lst, cat, meta, extras):
    """Busca el factor de precio puesto en obra que lleva el total a la meta.
    Cuando el factor es negativo la mano de obra se mantiene en el jornal de referencia."""
    lo, hi = -0.8, 2.0
    for _ in range(90):
        mid = (lo + hi) / 2
        pr = Precios(mid, max(mid, 0.0))
        if totales(partidas, lst, cat, pr, extras)[2] < meta:
            lo = mid
        else:
            hi = mid
    # el total es escalonado por los redondeos: se elige el factor de 4 decimales
    # más cercano por debajo de la meta + tolerancia
    f = round(hi, 6)
    return Precios(f, max(f, 0.0))


# ------------------------------------------------------------------ utilidades de hoja
def put(ws, ref, valor, font=F_N, fmt=None, fill=None, border=None, align=None):
    c = ws[ref]
    c.value = valor
    if font is not None:
        c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = align
    return c


def pie(ws, lote, horizontal):
    ws.oddFooter.left.text = (f"{OFERENTE} – Lote {lote}\n{REPRESENTANTE}\n"
                              "Representante Legal · CODIA No. 20798")
    ws.oddFooter.left.font = T_ROM
    ws.oddFooter.left.size = 8
    ws.oddFooter.center.text = "Página &P de &N"
    ws.oddFooter.center.font = T_ROM
    ws.oddFooter.center.size = 8
    ws.oddFooter.right.text = "&G"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.orientation = "landscape" if horizontal else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.75
    ws.page_margins.top = 1.0
    ws.page_margins.bottom = 1.35
    ws.page_margins.header = 0.5
    ws.page_margins.footer = 0.25


def membrete(ws, ncols, lote, obra, asunto):
    last = get_column_letter(ncols)
    for r, txt, f in ((1, OFERENTE, F_T1), (2, f"Oferente — {PROCESO} · LOTE {lote}", F_T2), (3, TEL, F_T3)):
        ws.merge_cells(f"A{r}:{last}{r}")
        put(ws, f"A{r}", txt, f, align=Alignment(horizontal="center", vertical="center"))
    for col in range(1, ncols + 1):
        ws.cell(3, col).border = Border(bottom=MED)
    ws.row_dimensions[1].height = 24
    for r, lab, txt in ((5, "Sres.:", f"{INSTITUCION} — Comité de Compras y Contrataciones"),
                        (6, "Obra:", obra), (7, "Asunto:", f"{asunto} — {PROCESO}")):
        put(ws, f"A{r}", lab, F_LB)
        ws.merge_cells(f"B{r}:{last}{r}")
        put(ws, f"B{r}", txt, F_LN, align=Alignment(horizontal="left", vertical="center", wrap_text=True))
    ws.row_dimensions[6].height = 28


def cabecera(ws, fila, titulos):
    for i, t in enumerate(titulos, start=1):
        put(ws, f"{get_column_letter(i)}{fila}", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    ws.row_dimensions[fila].height = 34
    ws.print_title_rows = f"{fila}:{fila}"


def anchos(ws, w):
    for i, x in enumerate(w, start=1):
        ws.column_dimensions[get_column_letter(i)].width = x


# ------------------------------------------------------------------ hojas de precios
class Libro:
    """Construye las hojas comunes y guarda las referencias de cada insumo."""

    def __init__(self, wb, cat, pr, lote, obra):
        self.wb, self.cat, self.pr, self.lote, self.obra = wb, cat, pr, lote, obra
        self.ref_ins: dict[str, int] = {}
        self.ref_maq: dict[str, int] = {}
        self.ref_mo: dict[str, int] = {}

    def insumos(self, usados):
        ws = self.wb.create_sheet("LISTADO DE INSUMOS")
        membrete(ws, 8, self.lote, self.obra, "LISTADO DE PRECIOS DE MATERIALES E INSUMOS (ITBIS TRANSPARENTADO)")
        cabecera(ws, 9, ["CÓDIGO", "DESCRIPCIÓN", "UD", "NATURALEZA", "PRECIO UNITARIO CON ITBIS", "% ITBIS",
                         "PRECIO SIN ITBIS", "ITBIS"])
        anchos(ws, [12, 62, 8, 12, 16, 9, 15, 13])
        con_itbis, _, _ = tabla_precios(self.cat, self.pr)
        mats = sorted((k for k in usados if self.cat.items[k].tipo == "M"), key=codigo_insumo)
        r = 10
        for k in mats:
            it = self.cat.items[k]
            put(ws, f"A{r}", codigo_insumo(k), border=BOX, align=CENTRO)
            put(ws, f"B{r}", it.descripcion, border=BOX, align=IZQ)
            put(ws, f"C{r}", it.unidad.upper(), border=BOX, align=CENTRO)
            put(ws, f"D{r}", "Material", border=BOX, align=CENTRO)
            put(ws, f"E{r}", con_itbis[k], fmt=RD, border=BOX)
            put(ws, f"F{r}", ITBIS, fmt="0%", border=BOX, align=CENTRO)
            put(ws, f"G{r}", f"=ROUND(E{r}/(1+F{r}),2)", fmt=RD, border=BOX)
            put(ws, f"H{r}", f"=E{r}-G{r}", fmt=RD, border=BOX)
            self.ref_ins[k] = r
            r += 1
        pie(ws, self.lote, True)

    def maquinaria(self, usados):
        ws = self.wb.create_sheet("MAQUINARIA")
        membrete(ws, 7, self.lote, self.obra, "LISTA DE PRECIOS DE MAQUINARIAS Y EQUIPOS (ITBIS TRANSPARENTADO)")
        cabecera(ws, 9, ["CÓDIGO", "DESCRIPCIÓN", "UD", "PRECIO UNITARIO CON ITBIS", "% ITBIS",
                         "PRECIO SIN ITBIS", "ITBIS"])
        anchos(ws, [12, 62, 8, 16, 9, 15, 13])
        con_itbis, _, _ = tabla_precios(self.cat, self.pr)
        eqs = sorted((k for k in usados if self.cat.items[k].tipo == "E"), key=codigo_insumo)
        r = 10
        for k in eqs:
            it = self.cat.items[k]
            put(ws, f"A{r}", codigo_insumo(k), border=BOX, align=CENTRO)
            put(ws, f"B{r}", it.descripcion, border=BOX, align=IZQ)
            put(ws, f"C{r}", it.unidad.upper(), border=BOX, align=CENTRO)
            put(ws, f"D{r}", con_itbis[k], fmt=RD, border=BOX)
            put(ws, f"E{r}", ITBIS, fmt="0%", border=BOX, align=CENTRO)
            put(ws, f"F{r}", f"=ROUND(D{r}/(1+E{r}),2)", fmt=RD, border=BOX)
            put(ws, f"G{r}", f"=D{r}-F{r}", fmt=RD, border=BOX)
            self.ref_maq[k] = r
            r += 1
        pie(ws, self.lote, True)

    def mano_obra(self, usados):
        ws = self.wb.create_sheet("MANO DE OBRA")
        membrete(ws, 8, self.lote, self.obra, "LISTA DE PRECIOS DEL PERSONAL – PRECIOS BÁSICOS Y CARGAS SOCIALES")
        anchos(ws, [12, 70, 8, 15, 15, 14, 13, 16])
        put(ws, "A9", "COMPOSICIÓN DEL FACTOR MULTIPLICADOR (CARGAS SOCIALES)", F_CAP)
        put(ws, "B10", "CONCEPTO", F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
        ws.merge_cells("B10:C10")
        put(ws, "D10", "% S/ SALARIO", F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
        r = 11
        for txt, p in CARGAS:
            ws.merge_cells(f"B{r}:C{r}")
            put(ws, f"B{r}", txt, border=BOX, align=IZQ)
            put(ws, f"D{r}", p, fmt="0.00%", border=BOX, align=Alignment(horizontal="right"))
            r += 1
        ws.merge_cells(f"B{r}:C{r}")
        put(ws, f"B{r}", "TOTAL CARGAS SOCIALES", F_TOT, fill=FILL_CL, border=BOX)
        put(ws, f"D{r}", f"=SUM(D11:D{r - 1})", F_TOT, fmt="0.00%", border=BOX)
        tot = r
        r += 1
        ws.merge_cells(f"B{r}:C{r}")
        put(ws, f"B{r}", "FACTOR MULTIPLICADOR (FM) = 1 + TOTAL CARGAS SOCIALES", F_HD, fill=FILL_AZ, border=BOX)
        put(ws, f"D{r}", f"=1+D{tot}", Font(name="Arial", size=11, bold=True, color="7F6000"), fmt="0.0000",
            fill=FILL_FM, border=Border(left=MED, right=MED, top=MED, bottom=MED))
        fm_ref = f"$D${r}"
        r += 2
        hdr = r
        for i, t in enumerate(["CÓDIGO", "DESCRIPCIÓN", "UD", "PRECIO BÁSICO", "FACTOR TOTAL (FM)",
                               "% DE M.O. SUJETO AL FACTOR", "FACTOR APLICADO", "PRECIO UNITARIO FINAL"], 1):
            put(ws, f"{get_column_letter(i)}{r}", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
        ws.row_dimensions[r].height = 34
        ws.print_title_rows = f"{hdr}:{hdr}"
        _, basico, _ = tabla_precios(self.cat, self.pr)
        r += 1
        for of in sorted(usados, key=lambda o: OFICIOS[o][0]):
            cod, desc = OFICIOS[of]
            put(ws, f"A{r}", cod, border=BOX, align=CENTRO)
            put(ws, f"B{r}", desc, border=BOX, align=IZQ)
            put(ws, f"C{r}", "DIA", border=BOX, align=CENTRO)
            put(ws, f"D{r}", basico[of], fmt=RD, border=BOX)
            put(ws, f"E{r}", f"={fm_ref}", fmt="0.0000", border=BOX)
            put(ws, f"F{r}", 1, fmt="0%", border=BOX, align=CENTRO)
            put(ws, f"G{r}", f"=1+(E{r}-1)*F{r}", fmt="0.0000", border=BOX)
            put(ws, f"H{r}", f"=ROUND(D{r}*G{r},2)", fmt=RD, border=BOX)
            self.ref_mo[of] = r
            r += 1
        pie(ws, self.lote, True)

    # -------------------------------------------------------------- análisis
    def analisis(self, filas, partidas):
        ws = self.wb.create_sheet("ANÁLISIS DE COSTOS")
        membrete(ws, 12, self.lote, self.obra,
                 "ANÁLISIS DE COSTOS UNITARIOS (ITBIS TRANSPARENTADO EN MATERIALES Y EQUIPOS)")
        cabecera(ws, 9, ["CÓDIGO", "NAT", "UD", "RESUMEN", "CANT.", "UD", "P.U. SIN ITBIS", "ITBIS",
                         "P.U. CON ITBIS", "IMPORTE SIN ITBIS", "ITBIS", "IMPORTE CON ITBIS"])
        anchos(ws, [11, 12, 7, 60, 11, 7, 14, 12, 14, 15, 13, 15])
        por_fila = {id(p.fila): p for p in partidas}
        r = 10
        filas_pu = {}
        for f in filas:
            if f.tipo == "capitulo":
                for c in range(1, 13):
                    ws.cell(r, c).fill = FILL_CL
                put(ws, f"A{r}", f.item, F_CAP, fill=FILL_CL, align=CENTRO)
                put(ws, f"D{r}", f.descripcion.upper(), F_CAP, fill=FILL_CL, align=IZQ)
                r += 1
                continue
            p = por_fila[id(f)]
            cab = r
            lineas = p.lineas
            n_lin = len(lineas) + (1 if any(g == "O" for g, _, _ in lineas) else 0)
            tot = cab + n_lin + 1
            und = f.unidad
            for c in range(1, 13):
                ws.cell(r, c).fill = FILL_AZ
                ws.cell(r, c).border = BOX
                ws.cell(r, c).font = F_HD
            vals = {"A": f.item, "B": "Partida", "C": und, "D": f.descripcion, "E": 1, "F": und,
                    "G": f"=J{tot}", "H": f"=K{tot}", "I": f"=L{tot}",
                    "J": f"=G{r}*E{r}", "K": f"=H{r}*E{r}", "L": f"=I{r}*E{r}"}
            for col, v in vals.items():
                al = IZQ if col == "D" else (CENTRO if col in "ABCF" else None)
                put(ws, f"{col}{r}", v, F_HD, fmt=MONEY if col in "EGHIJKL" else None, fill=FILL_AZ,
                    border=BOX, align=al)
            filas_pu[id(f)] = r
            r += 1
            prim = r
            for g, k, q in lineas:
                if g in ("M", "E"):
                    it = self.cat.items[k]
                    hoja, fr = (("'LISTADO DE INSUMOS'", self.ref_ins[k]) if g == "M"
                                else ("MAQUINARIA", self.ref_maq[k]))
                    h, i = (f"={hoja}!$H${fr}", f"={hoja}!$E${fr}") if g == "M" else \
                        (f"={hoja}!$G${fr}", f"={hoja}!$D${fr}")
                    fila = [codigo_insumo(k), "Material" if g == "M" else "Maquinaria", it.unidad.upper(),
                            it.descripcion, q, it.unidad.upper(), f"=I{r}-H{r}", h, i]
                elif g == "A":
                    fila = ["ACC%PVC", "Material", "%", "Accesorios de PVC y pegamento (% del material de tubería)",
                            q, "%", f"=I{r}-H{r}", f"=I{r}-I{r}/1.18",
                            f'=SUMIF(B{prim}:B{r - 1},"Material",L{prim}:L{r - 1})/100']
                else:
                    cod, desc = OFICIOS[k]
                    fila = [cod, "Mano de obra", "DIA", desc, q, "DIA", f"=I{r}-H{r}", 0,
                            f"='MANO DE OBRA'!$H${self.ref_mo[k]}"]
                self._linea(ws, r, fila, link=g != "A")
                r += 1
            if any(g == "O" for g, _, _ in lineas):
                fila = ["H%FH", "Material", "%", "Herramientas menores y equipo de seguridad (% de la mano de obra)",
                        round(HERRAMIENTAS * 100, 4), "%", f"=I{r}-H{r}", f"=I{r}-I{r}/1.18",
                        f'=SUMIF(B{prim}:B{r - 1},"Mano de obra",L{prim}:L{r - 1})/100']
                self._linea(ws, r, fila, link=False)
                r += 1
            assert r == tot, (f.item, r, tot)
            for c in range(1, 13):
                ws.cell(r, c).fill = FILL_CL
                ws.cell(r, c).border = BOX
            put(ws, f"D{r}", f"Total {f.item} – precio unitario por {und}", F_TOT, fill=FILL_CL, border=BOX,
                align=Alignment(horizontal="right"))
            for col in "JKL":
                put(ws, f"{col}{r}", f"=SUM({col}{prim}:{col}{r - 1})", F_TOT, fmt=MONEY, fill=FILL_CL, border=BOX)
            r += 2
        pie(ws, self.lote, True)
        return filas_pu

    @staticmethod
    def _linea(ws, r, fila, link):
        for i, v in enumerate(fila, start=1):
            col = get_column_letter(i)
            font = F_N9 if col == "B" else F_N
            if link and col in "HI" and isinstance(v, str) and "!" in v:
                font = F_LINK
            fmt = Q4 if col == "E" else (MONEY if col in "GHI" else None)
            al = IZQ if col == "D" else (CENTRO if col in "ABCF" else None)
            put(ws, f"{col}{r}", v, font, fmt=fmt, border=BOX, align=al)
        for col, frm in (("J", f"=E{r}*G{r}"), ("K", f"=E{r}*H{r}"), ("L", f"=E{r}*I{r}")):
            put(ws, f"{col}{r}", frm, F_N, fmt=MONEY, border=BOX)


# ------------------------------------------------------------------ resumen
def hoja_resumen(wb, filas, filas_pu, lote, centro, logo):
    ws = wb.create_sheet("RESUMEN DE ANÁLISIS", 1)
    anchos(ws, [11.3, 71.6, 12.1, 15, 15, 2, 21.7])
    if logo:
        img = XLImage(logo)
        img.width, img.height = 230, 131
        img.anchor = "A1"
        ws.add_image(img)
    for r in range(1, 6):
        ws.row_dimensions[r].height = 20
    ws.merge_cells("A6:G6")
    put(ws, "A6", f"LISTADO DE RESUMEN DE ANÁLISIS DE COSTOS — {OBJETO.upper()}",
        Font(name=T_ROM, size=12, bold=True), align=CENTRO,
        border=Border(top=MED, bottom=MED, left=MED, right=MED))
    ws.row_dimensions[6].height = 33
    ws.merge_cells("A7:G7")
    put(ws, "A7", f"OFERENTE: {OFERENTE}   ·   LOTE {lote} – {centro.upper()}", Font(name=T_ROM, size=10, bold=True),
        align=Alignment(horizontal="center"))
    hb = Font(name=T_ROM, size=11, bold=True)
    for col, t in zip("ABCDEG", ["ITEM", "DESCRIPCIÓN", "UND.", "P.U. SIN ITBIS", "ITBIS", "P.U. (RD$)"]):
        put(ws, f"{col}8", t, hb, align=Alignment(horizontal="center"), border=Border(bottom=THIN, top=THIN))
    ws.print_title_rows = "8:8"
    fb = Font(name=T_ROM, size=11, bold=True)
    fn = Font(name=T_ROM, size=11)
    r = 10
    for f in filas:
        if f.tipo == "capitulo":
            r += 1
            put(ws, f"A{r}", f.item, fb, align=Alignment(horizontal="center", vertical="top"))
            put(ws, f"B{r}", f.descripcion, fb, align=IZQ)
            r += 1
            continue
        a = filas_pu[id(f)]
        put(ws, f"A{r}", f.item, fn, align=Alignment(horizontal="center", vertical="top"))
        put(ws, f"B{r}", f.descripcion, fn, align=IZQ)
        put(ws, f"C{r}", f.unidad, fn, align=Alignment(horizontal="center", vertical="top"))
        put(ws, f"D{r}", f"='ANÁLISIS DE COSTOS'!G{a}", fn, fmt=MONEY)
        put(ws, f"E{r}", f"='ANÁLISIS DE COSTOS'!H{a}", fn, fmt=MONEY)
        put(ws, f"G{r}", f"=ROUND('ANÁLISIS DE COSTOS'!I{a},2)", fn, fmt=MONEY)
        r += 1
    pie(ws, lote, False)
    ws.print_area = f"A1:G{r}"


# ------------------------------------------------------------------ listado de la institución
def _texto(v):
    return str(v or "").strip().upper()


def hoja_listado(wb_inst, ws_vals, lst, partidas, filas_pu, montos_py, lote):
    """Llena el formulario de la institución: P.U. desde el análisis, importes, indirectos y totales."""
    ws = wb_inst.worksheets[0]
    ws.title = "LISTADO DE PARTIDAS"
    fmt_money = "#,##0.00"
    # 1) cantidades: sustituir fórmulas (algunas apuntan a libros externos) por su valor
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                if "[" in c.value or c.column == 3:
                    v = ws_vals.cell(c.row, c.column).value
                    if c.column == 3 or "[" in c.value:
                        c.value = v
            if c.column > 9 and c.value is not None:
                c.value = None
    # 2) partidas
    primera = min(p.fila.fila for p in partidas)
    ultima = max(p.fila.fila for p in partidas)
    for p in partidas:
        r = p.fila.fila
        ws.cell(r, 3).value = p.fila.cantidad
        a = filas_pu[id(p.fila)]
        c = ws.cell(r, 5)
        c.value = f"=ROUND('ANÁLISIS DE COSTOS'!$I${a},2)"
        c.number_format = fmt_money
        c = ws.cell(r, 6)
        c.value = f"=ROUND(C{r}*E{r},2)"
        c.number_format = fmt_money
    # columna de subtotales por capítulo (G) se deja como la institución la tiene, si la tiene
    # 3) subtotal directo
    sub = lst.fila_subtotal
    col_sub = 7
    put(ws, f"G{sub}", f"=ROUND(SUM(F{primera}:F{ultima}),2)", None, fmt=fmt_money)
    ws[f"G{sub}"].font = copy.copy(ws[f"A{sub}"].font) if ws[f"A{sub}"].font else Font(bold=True)
    ws[f"G{sub}"].font = Font(name=ws[f"B{sub}"].font.name or T_ROM, size=ws[f"B{sub}"].font.sz or 11, bold=True)
    # 4) indirectos: columna de importes donde la institución los calcula
    col_ind = None
    for it in lst.indirectos:
        for col in (7, 6):
            v = ws_vals.cell(it.fila, col).value
            f0 = ws.cell(it.fila, col).value
            if it.porcentaje is not None and (isinstance(f0, str) and f0.startswith("=") or isinstance(v, (int, float))):
                col_ind = col_ind or col
    col_ind = col_ind or 7
    L = get_column_letter(col_ind)
    dt_ref = None
    for it in lst.indirectos:
        if it.porcentaje is not None and es_dt(it.nombre) and dt_ref is None:
            dt_ref = f"{L}{it.fila}"
    for it in lst.indirectos:
        r = it.fila
        if it.porcentaje is not None and not es_itbis(it.nombre):
            ws.cell(r, 3).value = it.porcentaje
            frm = f"=ROUND($G${sub}*C{r},2)"
        elif es_itbis(it.nombre):
            ws.cell(r, 3).value = it.porcentaje
            frm = f"=ROUND({dt_ref}*C{r},2)"
        else:
            frm = montos_py[r]
            # la institución dejó el monto en otra columna: se lleva a la columna de importes
            for col in range(4, 8):
                if col != col_ind and isinstance(ws.cell(r, col).value, (int, float)) and ws.cell(r, col).value > 1:
                    ws.cell(r, col).value = None
        c = ws.cell(r, col_ind)
        c.value = frm
        c.number_format = fmt_money
    filas_ind = [it.fila for it in lst.indirectos]
    # 5) subtotal de indirectos y total general
    r_sub_ind = r_tot = None
    for r in range(max(filas_ind) + 1, ws.max_row + 1):
        t = " ".join(_texto(ws.cell(r, c).value) for c in range(1, 4))
        if r_sub_ind is None and "TOTAL" in t and ("INDIRECTO" in t or "GASTOS GENERALES" in t):
            r_sub_ind = r
        elif "TOTAL GENERAL" in t:
            r_tot = r
            break
    # el formato del lote 5 trae los indirectos en F y el total en F
    col_tot = 7
    if r_tot and isinstance(ws.cell(r_tot, 6).value, str) and str(ws.cell(r_tot, 6).value).startswith("="):
        col_tot = 6
    if r_sub_ind:
        c = ws.cell(r_sub_ind, col_tot if col_tot == 6 else 7)
        c.value = f"=ROUND(SUM({L}{min(filas_ind)}:{L}{max(filas_ind)}),2)"
        c.number_format = fmt_money
        c.font = Font(name=ws.cell(r_sub_ind, 2).font.name or T_ROM, size=ws.cell(r_sub_ind, 2).font.sz or 11, bold=True)
        sub_ind_ref = f"{get_column_letter(c.column)}{r_sub_ind}"
    else:
        sub_ind_ref = f"SUM({L}{min(filas_ind)}:{L}{max(filas_ind)})"
    if r_tot:
        c = ws.cell(r_tot, col_tot)
        c.value = f"=G{sub}+{sub_ind_ref}"
        c.number_format = fmt_money
        c.font = Font(name=ws.cell(r_tot, 2).font.name or T_ROM, size=ws.cell(r_tot, 2).font.sz or 11, bold=True)
    # 6) datos del oferente y fecha en el encabezado del formulario
    for row in ws.iter_rows(min_row=1, max_row=primera):
        for c in row:
            t = _texto(c.value)
            if t in ("CONTRATISTA:", "EMPRESA:"):
                c.value = f"{c.value.strip()} {OFERENTE}"
            elif t in ("FECHA:",):
                nxt = ws.cell(c.row, c.column + 1)
                if nxt.value in (None, ""):
                    nxt.value = FECHA
                else:
                    c.value = f"FECHA: {FECHA}"
            elif t.startswith("PREST. DE FECHA"):
                c.value = f"PREST. DE FECHA: {FECHA}"
    from openpyxl.worksheet.pagebreak import ColBreak, RowBreak
    ws.row_breaks = RowBreak()
    ws.col_breaks = ColBreak()
    ws.page_setup.scale = None
    pie(ws, lote, False)
    ws.page_margins.left = ws.page_margins.right = 0.7
    ws.page_margins.top = 0.75
    ultima_fila = (r_tot or ws.max_row) + 1
    ws.print_area = f"A1:G{ultima_fila}"
    return r_tot, col_tot


# ------------------------------------------------------------------ libros
def usados_de(partidas):
    ins, mo = set(), set()
    for p in partidas:
        for g, k, _ in p.lineas:
            if g in ("M", "E"):
                ins.add(k)
            elif g == "O":
                mo.add(k)
    return ins, mo


def construir(listado_xlsx, lst, partidas, cat, pr, lote, centro, ubicacion, salida, firma, logo):
    obra = f"{OBJETO} — LOTE {lote}: {centro}, {ubicacion}"
    ins, mo = usados_de(partidas)
    rutas = {}
    # --- OFERTA ECONOMICA: formulario institucional + hojas de soporte
    wb = openpyxl.load_workbook(listado_xlsx, keep_links=False)
    wv = openpyxl.load_workbook(listado_xlsx, data_only=True, keep_links=False)
    for extra in wb.worksheets[1:]:
        wb.remove(extra)
    for dn in list(wb.defined_names):
        if dn not in ("_xlnm.Print_Area", "_xlnm.Print_Titles"):
            del wb.defined_names[dn]
    lb = Libro(wb, cat, pr, lote, obra)
    lb.insumos(ins)
    lb.mano_obra(mo)
    lb.maquinaria(ins)
    filas_pu = lb.analisis(lst.filas, partidas)
    hoja_resumen(wb, lst.filas, filas_pu, lote, centro, logo)
    _, _, _, montos = totales(partidas, lst, cat, pr, EXTRAS.get(lote, {}))
    hoja_listado(wb, wv.worksheets[0], lst, partidas, filas_pu, montos, lote)
    orden = ["LISTADO DE PARTIDAS", "RESUMEN DE ANÁLISIS", "LISTADO DE INSUMOS", "MANO DE OBRA", "MAQUINARIA",
             "ANÁLISIS DE COSTOS"]
    wb._sheets = [wb[n] for n in orden]
    wb.active = 0
    os.makedirs(os.path.join(salida, "1_OFERTA ECONOMICA"), exist_ok=True)
    ruta = os.path.join(salida, "1_OFERTA ECONOMICA", f"LOTE {lote} - OFERTA ECONOMICA LANTANAS.xlsx")
    wb.save(ruta)
    if firma:
        firma_hf.insertar(ruta, firma)
    rutas["oferta"] = ruta
    # --- ANALISIS DE COSTOS UNITARIOS (libro independiente)
    wb2 = openpyxl.Workbook()
    wb2.remove(wb2.active)
    lb2 = Libro(wb2, cat, pr, lote, obra)
    lb2.insumos(ins)
    lb2.mano_obra(mo)
    lb2.maquinaria(ins)
    lb2.analisis(lst.filas, partidas)
    wb2._sheets = [wb2[n] for n in ["ANÁLISIS DE COSTOS", "LISTADO DE INSUMOS", "MANO DE OBRA", "MAQUINARIA"]]
    wb2.active = 0
    os.makedirs(os.path.join(salida, "8_ANALISIS DE COSTOS"), exist_ok=True)
    ruta2 = os.path.join(salida, "8_ANALISIS DE COSTOS", f"LOTE {lote} - ANALISIS DE COSTOS UNITARIOS LANTANAS.xlsx")
    wb2.save(ruta2)
    if firma:
        firma_hf.insertar(ruta2, firma)
    rutas["analisis"] = ruta2
    return rutas


# indirectos de monto fijo que la institución deja en cero (se cotizan)
EXTRAS: dict[str, dict[str, float]] = {}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("listado")
    ap.add_argument("--lote", required=True)
    ap.add_argument("--centro", required=True)
    ap.add_argument("--ubicacion", required=True)
    ap.add_argument("--referencia", type=float, required=True)
    ap.add_argument("--objetivo", type=float, default=0.986)
    ap.add_argument("--salida", required=True)
    ap.add_argument("--firma")
    ap.add_argument("--logo")
    ap.add_argument("--json", help="guarda el resumen del lote (partidas, MO, rendimientos) en este archivo")
    a = ap.parse_args()

    lst = listado.leer(a.listado)
    cat = Catalogo()
    partidas = preparar(lst, cat)
    redondear_cantidades(partidas)
    extras = {it.nombre: 85000.0 for it in lst.indirectos
              if it.porcentaje is None and re.search("CALIDAD|PROBETAS", it.nombre.upper())}
    EXTRAS[a.lote] = extras
    pr = calibrar(partidas, lst, cat, a.referencia * a.objetivo, extras)
    directo, ind, total, montos = totales(partidas, lst, cat, pr, extras)
    rutas = construir(a.listado, lst, partidas, cat, pr, a.lote, a.centro, a.ubicacion, a.salida, a.firma, a.logo)
    base = totales(partidas, lst, cat, Precios(0.0, 0.0), extras)
    totales(partidas, lst, cat, pr, extras)
    con_itbis, _, final = tabla_precios(cat, pr)
    comp = {"materiales": 0.0, "equipos": 0.0, "mano_obra": 0.0}
    for p in partidas:
        mat = eq = mo = 0.0
        for g, k, q in p.lineas:
            if g == "M":
                mat += q * con_itbis[k]
            elif g == "A":
                mat += q * mat / 100
            elif g == "E":
                eq += q * con_itbis[k]
            else:
                mo += q * final[k]
        comp["materiales"] += p.fila.cantidad * mat
        comp["equipos"] += p.fila.cantidad * eq
        comp["mano_obra"] += p.fila.cantidad * mo * (1 + HERRAMIENTAS)
    tot_c = sum(comp.values())
    comp = {k: round(v / tot_c, 4) for k, v in comp.items()}
    res = {"lote": a.lote, "composicion": comp, "indirectos_lista": [
               {"nombre": it.nombre, "porcentaje": it.porcentaje, "monto": montos.get(it.fila)} for it in lst.indirectos], "centro": a.centro, "ubicacion": a.ubicacion, "referencia": a.referencia,
           "fm": pr.fm, "fmo": pr.fmo, "directo": directo, "indirectos": ind, "total": total,
           "total_precios_base": base[2], "rutas": rutas,
           "partidas": [{"item": p.fila.item, "descripcion": p.fila.descripcion, "unidad": p.fila.unidad,
                         "cantidad": p.fila.cantidad, "pu": p.pu, "tipo": p.apu.tipo,
                         "pu_sin_itbis": round(pu_sin_itbis(p, con_itbis, final), 2),
                         "rendimiento": p.apu.rendimiento, "cuadrilla": p.apu.cuadrilla,
                         "mo": [[k, q] for g, k, q in p.lineas if g == "O"]} for p in partidas],
           "filas": [{"tipo": f.tipo, "item": f.item, "descripcion": f.descripcion} for f in lst.filas],
           "mano_obra": {o: {"codigo": OFICIOS[o][0], "descripcion": OFICIOS[o][1],
                             "jornal": tabla_precios(cat, pr)[2][o]} for o in usados_de(partidas)[1]}}
    if a.json:
        with open(a.json, "w", encoding="utf-8") as fh:
            json.dump(res, fh, ensure_ascii=False, indent=1)
    print(f"Lote {a.lote}: partidas={len(partidas)} fm={pr.fm:+.4%} fmo={pr.fmo:+.4%} directo={directo:,.2f} "
          f"total={total:,.2f} ({total / a.referencia:.3%}) | a precios base {base[2]:,.2f}")


if __name__ == "__main__":
    main()
