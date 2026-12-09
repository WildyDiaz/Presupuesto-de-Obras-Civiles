"""Genera la oferta económica (Sobre B) en Excel para un lote del proceso
INEFI-CCC-CP-2026-0049, con fórmulas vivas:

  PRESUPUESTO · ANALISIS DE COSTOS · RESUMEN DE ANALISIS · LISTADO DE INSUMOS
  LISTADO DE MANO DE OBRA · RENDIMIENTOS · CRONOGRAMA · FLUJO DE CAJA

y un archivo de CONTROL INTERNO (no se entrega) con la calibración.

Uso:  python generar.py <listado.xls[x]> --lote 3 --nombre "..." --referencia 18400000 \
          --salida carpeta [--objetivo 0.986] [--semanas 16]
"""
from __future__ import annotations

import argparse
import math
import os
from dataclasses import dataclass

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

import apu as apumod
import listado
from precios import (CARGAS_SOCIALES, EQUIPOS, HERRAMIENTAS, ITBIS, MANO_OBRA, MATERIALES,
                     REF_CONSTRUCOSTO)

OFERENTE = "LANTANAS BUSINESS CORP, S.R.L."
RNC = "1-31-20942-4"
RPE = "124055"
REPRESENTANTE = "Ing. Wilton Osiris Díaz Valenzuela"
CODIA = "CODIA 20798"
PROCESO = "INEFI-CCC-CP-2026-0049"
INSTITUCION = "INSTITUTO NACIONAL DE EDUCACIÓN FÍSICA (INEFI)"
FECHA = "11/12/2026"
ACCES_PCT = 12.0      # accesorios PVC, % del material de tubería

F_TIT = Font(name="Arial", size=11, bold=True)
F_B = Font(name="Arial", size=9, bold=True)
F_N = Font(name="Arial", size=9)
F_S = Font(name="Arial", size=8)
FILL_H = PatternFill("solid", fgColor="D9E1F2")
FILL_C = PatternFill("solid", fgColor="F2F2F2")
FILL_G = PatternFill("solid", fgColor="4472C4")
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
QTY = '#,##0.00'
QTY4 = '#,##0.0000'


# --------------------------------------------------------------- insumos
@dataclass
class Insumo:
    clave: str
    tipo: str          # 'M' material, 'E' equipo
    descripcion: str
    unidad: str
    base: float
    ref: str = ""


class Catalogo:
    def __init__(self):
        self.items: dict[str, Insumo] = {}
        self.adhoc = 0

    def de_componente(self, c) -> str | None:
        if c[0] == "M":
            if c[1] == "ACCP":
                return None
            d, u, p = MATERIALES[c[1]]
            self.items.setdefault(c[1], Insumo(c[1], "M", d, u, p, REF_CONSTRUCOSTO.get(c[1], "")))
            return c[1]
        if c[0] == "E":
            d, u, p = EQUIPOS[c[1]]
            self.items.setdefault(c[1], Insumo(c[1], "E", d, u, p, REF_CONSTRUCOSTO.get(c[1], "")))
            return c[1]
        if c[0] == "X":
            for k, it in self.items.items():
                if it.descripcion == c[1] and it.unidad == c[2] and abs(it.base - c[3]) < 0.005:
                    return k
            self.adhoc += 1
            k = f"S{self.adhoc:03d}"
            self.items[k] = Insumo(k, "M", c[1], c[2], c[3], "Cotización")
            return k
        return None


def r2(x: float) -> float:
    """ROUND de Excel (mitad hacia arriba, lejos de cero)."""
    return math.floor(abs(x) * 100 + 0.5 + 1e-9) / 100 * (1 if x >= 0 else -1)


# ------------------------------------------------------------- cálculo
@dataclass
class PartidaCalc:
    fila: listado.Fila
    apu: apumod.APU
    lineas: list           # (grupo, clave|oficio, cantidad)
    pu: float = 0.0
    mo: float = 0.0
    mat: float = 0.0


def preparar(lst: listado.Listado, cat: Catalogo) -> list[PartidaCalc]:
    out = []
    for f in lst.partidas:
        a = apumod.clasificar(f.descripcion, f.unidad, f.cantidad)
        lineas = []
        for c in a.componentes:
            if c[0] == "O":
                if c[2] > 0:
                    lineas.append(("O", c[1], c[2]))
                continue
            if c[0] == "M" and c[1] == "ACCP":
                lineas.append(("A", "ACCP", ACCES_PCT))
                continue
            k = cat.de_componente(c)
            q = c[4] if c[0] == "X" else c[2]
            if q:
                lineas.append(("E" if c[0] == "E" else "M", k, q))
        # el renglón de accesorios va al final de los materiales
        acc = [x for x in lineas if x[0] == "A"]
        lineas = [x for x in lineas if x[0] != "A"]
        if acc:
            idx = max([i for i, x in enumerate(lineas) if x[0] == "M"], default=-1) + 1
            lineas.insert(idx, acc[0])
        out.append(PartidaCalc(f, a, lineas))
    return out


def precios_obra(cat: Catalogo, fz: float):
    pm = {k: r2(it.base * (1 + fz)) for k, it in cat.items.items()}
    jor = {o: r2(b * (1 + CARGAS_SOCIALES) * (1 + fz)) for o, b in MANO_OBRA.items()}
    return pm, jor


def calcular(partidas, lst, cat, fz, extras):
    pm, jor = precios_obra(cat, fz)
    directo = 0.0
    for p in partidas:
        mat = eq = mo = 0.0
        for g, k, q in p.lineas:
            if g == "M":
                mat += q * pm[k]
            elif g == "A":
                mat += q / 100 * mat
            elif g == "E":
                eq += q * pm[k]
            else:
                mo += q * jor[k]
        itb = (mat + eq) * ITBIS
        her = mo * HERRAMIENTAS
        p.mat, p.mo = mat + eq + itb, mo + her
        p.pu = r2(mat + eq + itb + mo + her)
        directo += r2(p.fila.cantidad * p.pu)
    directo = r2(directo)
    ind = 0.0
    dt = 0.0
    for it in lst.indirectos:
        if it.porcentaje is not None and "ITBIS" not in it.nombre.upper():
            v = r2(directo * it.porcentaje)
            if dt == 0.0 and ("DIRECC" in it.nombre.upper() or "RESPONSABILIDAD" in it.nombre.upper()):
                dt = v
            ind += v
        elif it.porcentaje is None:
            ind += extras.get(it.nombre, it.monto or 0.0)
    for it in lst.indirectos:
        if "ITBIS" in it.nombre.upper():
            ind += r2(dt * it.porcentaje)
    return directo, r2(directo + ind)


def calibrar(partidas, lst, cat, objetivo, extras):
    lo, hi = -0.6, 2.0
    for _ in range(80):
        mid = (lo + hi) / 2
        _, tot = calcular(partidas, lst, cat, mid, extras)
        if tot < objetivo:
            lo = mid
        else:
            hi = mid
    fz = round(hi, 6)
    return fz, calcular(partidas, lst, cat, fz, extras)


# ------------------------------------------------------------ utilidades
def celda(ws, ref, valor, font=F_N, fmt=None, fill=None, border=None, align=None):
    c = ws[ref]
    c.value = valor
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


def encabezado(ws, titulo, lote, nombre, ncols, fila=1):
    last = get_column_letter(ncols)
    filas = [
        (OFERENTE, F_TIT),
        (f"RNC: {RNC}  ·  RPE: {RPE}", F_N),
        (f"{INSTITUCION}  ·  {PROCESO}", F_B),
        (f"LOTE {lote}: {nombre}", F_B),
        (titulo, F_TIT),
    ]
    for i, (t, f) in enumerate(filas):
        r = fila + i
        ws.merge_cells(f"A{r}:{last}{r}")
        celda(ws, f"A{r}", t, f, align=Alignment(horizontal="center"))
    ws[f"{last}{fila}"].alignment = Alignment(horizontal="right")
    return fila + len(filas) + 1


def pie_pagina(ws, horizontal=False):
    ws.oddFooter.left.text = f"{OFERENTE} · {PROCESO}"
    ws.oddFooter.left.size = 7
    ws.oddFooter.right.text = "Página &P de &N"
    ws.oddFooter.right.size = 7
    ws.oddHeader.right.text = f"Fecha: {FECHA}"
    ws.oddHeader.right.size = 7
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.orientation = "landscape" if horizontal else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.6


def firma(ws, fila, col_desde="A", col_hasta="G"):
    fila += 2
    ws.merge_cells(f"{col_desde}{fila}:{col_hasta}{fila}")
    celda(ws, f"{col_desde}{fila}", "_______________________________________", F_N,
          align=Alignment(horizontal="center"))
    for i, t in enumerate([REPRESENTANTE, f"{CODIA} · Representante legal", OFERENTE]):
        r = fila + 1 + i
        ws.merge_cells(f"{col_desde}{r}:{col_hasta}{r}")
        celda(ws, f"{col_desde}{r}", t, F_B if i == 0 else F_N, align=Alignment(horizontal="center"))
    return fila + 4


def etiqueta(ws, r, texto):
    ws.merge_cells(f"B{r}:E{r}")
    celda(ws, f"B{r}", texto, F_B, align=Alignment(horizontal="right"))


# --------------------------------------------------------------- libro
def construir(lst, partidas, cat, fz, lote, nombre, extras, semanas, salida_xlsx):
    wb = Workbook()
    ws_p = wb.active
    ws_p.title = "PRESUPUESTO"
    ws_a = wb.create_sheet("ANALISIS DE COSTOS")
    ws_r = wb.create_sheet("RESUMEN DE ANALISIS")
    ws_i = wb.create_sheet("LISTADO DE INSUMOS")
    ws_m = wb.create_sheet("LISTADO DE MANO DE OBRA")
    ws_n = wb.create_sheet("RENDIMIENTOS")
    ws_c = wb.create_sheet("CRONOGRAMA")
    ws_f = wb.create_sheet("FLUJO DE CAJA")

    # ---------------- LISTADO DE INSUMOS
    r = encabezado(ws_i, "LISTADO DE INSUMOS (MATERIALES Y EQUIPOS)", lote, nombre, 9)
    cab = ["Código", "Descripción", "Unidad", "Precio base RD$", "Transporte y acarreo a obra %",
           "Precio puesto en obra RD$", "ITBIS 18 %", "Precio con ITBIS RD$", "Referencia"]
    for j, t in enumerate(cab, 1):
        celda(ws_i, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_i.row_dimensions[r].height = 30
    r += 1
    celda(ws_i, f"A{r}", "Factor de transporte, acarreo y ubicación de la obra:", F_B)
    ws_i.merge_cells(f"A{r}:D{r}")
    celda(ws_i, f"E{r}", fz, F_B, fmt="0.00%", border=BOX)
    fz_ref = f"'LISTADO DE INSUMOS'!$E${r}"
    r += 1
    fila_insumo = {}
    orden = sorted(cat.items.values(), key=lambda it: (it.tipo != "M", it.clave.startswith("S"), it.descripcion))
    grupo = None
    for it in orden:
        g = "EQUIPOS" if it.tipo == "E" else "MATERIALES"
        if g != grupo:
            grupo = g
            celda(ws_i, f"A{r}", g, F_B, fill=FILL_C)
            ws_i.merge_cells(f"A{r}:I{r}")
            r += 1
        fila_insumo[it.clave] = r
        celda(ws_i, f"A{r}", it.clave, F_N, border=BOX)
        celda(ws_i, f"B{r}", it.descripcion, F_N, border=BOX, align=Alignment(wrap_text=True))
        celda(ws_i, f"C{r}", it.unidad, F_N, border=BOX, align=Alignment(horizontal="center"))
        celda(ws_i, f"D{r}", it.base, F_N, MONEY, border=BOX)
        celda(ws_i, f"E{r}", f"={fz_ref}", F_N, "0.00%", border=BOX)
        celda(ws_i, f"F{r}", f"=ROUND(D{r}*(1+E{r}),2)", F_N, MONEY, border=BOX)
        celda(ws_i, f"G{r}", f"=ROUND(F{r}*{ITBIS},2)", F_N, MONEY, border=BOX)
        celda(ws_i, f"H{r}", f"=F{r}+G{r}", F_N, MONEY, border=BOX)
        celda(ws_i, f"I{r}", ("ConstruCosto " + it.ref) if it.ref.startswith(("M", "E")) else (it.ref or "Cotización"),
              F_S, border=BOX)
        r += 1
    for col, w in zip("ABCDEFGHI", [8, 52, 8, 13, 12, 14, 12, 14, 18]):
        ws_i.column_dimensions[col].width = w
    ws_i.freeze_panes = "A9"
    firma(ws_i, r, "A", "I")
    pie_pagina(ws_i)

    # ---------------- LISTADO DE MANO DE OBRA
    r = encabezado(ws_m, "LISTADO DE MANO DE OBRA", lote, nombre, 7)
    cab = ["Oficio / categoría", "Unidad", "Jornal básico RD$", "Cargas sociales y prestaciones %",
           "Viáticos y transporte de personal %", "Jornal total RD$", "Referencia"]
    for j, t in enumerate(cab, 1):
        celda(ws_m, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws_m.row_dimensions[r].height = 30
    r += 1
    usados = sorted({k for p in partidas for g, k, q in p.lineas if g == "O"},
                    key=lambda o: -MANO_OBRA[o])
    fila_mo = {}
    cat_cc = {3294.79: "MA", 2614.83: "T1", 2091.53: "T2", 1411.59: "AY", 1098.26: "PE"}
    for o in usados:
        fila_mo[o] = r
        celda(ws_m, f"A{r}", o, F_N, border=BOX)
        celda(ws_m, f"B{r}", "día", F_N, border=BOX, align=Alignment(horizontal="center"))
        celda(ws_m, f"C{r}", MANO_OBRA[o], F_N, MONEY, border=BOX)
        celda(ws_m, f"D{r}", CARGAS_SOCIALES, F_N, "0.00%", border=BOX)
        celda(ws_m, f"E{r}", f"={fz_ref}", F_N, "0.00%", border=BOX)
        celda(ws_m, f"F{r}", f"=ROUND(C{r}*(1+D{r})*(1+E{r}),2)", F_N, MONEY, border=BOX)
        celda(ws_m, f"G{r}", f"ConstruCosto ({cat_cc.get(MANO_OBRA[o], '')})", F_S, border=BOX)
        r += 1
    for col, w in zip("ABCDEFG", [28, 8, 14, 14, 14, 14, 18]):
        ws_m.column_dimensions[col].width = w
    firma(ws_m, r, "A", "G")
    pie_pagina(ws_m)

    # ---------------- ANALISIS DE COSTOS
    ws = ws_a
    ws.merge_cells("A1:F1")
    celda(ws, "A1", OFERENTE, F_TIT, align=Alignment(horizontal="center"))
    ws.merge_cells("A2:F2")
    celda(ws, "A2", f"{PROCESO} · LOTE {lote}: {nombre}", F_B, align=Alignment(horizontal="center"))
    ws.merge_cells("A3:F3")
    celda(ws, "A3", "ANÁLISIS DE COSTOS UNITARIOS (ITBIS transparentado en materiales y equipos)", F_TIT,
          align=Alignment(horizontal="center"))
    r = 5
    fila_pu = []
    pag_inicio = 1
    for idx, p in enumerate(partidas):
        mats = [x for x in p.lineas if x[0] in ("M", "A")]
        eqs = [x for x in p.lineas if x[0] == "E"]
        mos = [x for x in p.lineas if x[0] == "O"]
        alto = 10 + len(mats) + len(eqs) + len(mos) + (1 if eqs else 0)
        if r - pag_inicio + alto > 54:
            ws.row_breaks.append(Break(id=r - 1))
            pag_inicio = r
        f = p.fila
        ws.merge_cells(f"B{r}:D{r}")
        celda(ws, f"A{r}", f"Partida {f.item}", F_B, fill=FILL_H, border=BOX)
        celda(ws, f"B{r}", f.descripcion, F_B, fill=FILL_H, border=BOX, align=Alignment(wrap_text=True))
        celda(ws, f"E{r}", "Unidad:", F_B, fill=FILL_H, border=BOX)
        celda(ws, f"F{r}", f.unidad, F_B, fill=FILL_H, border=BOX, align=Alignment(horizontal="center"))
        ws.row_dimensions[r].height = max(14, 12 * math.ceil(len(f.descripcion) / 60))
        r += 1
        for j, t in enumerate(["Código", "Descripción", "Unidad", "Cantidad", "Precio unit. RD$", "Subtotal RD$"], 1):
            celda(ws, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_C, border=BOX,
                  align=Alignment(horizontal="center"))
        r += 1
        celda(ws, f"A{r}", "MATERIALES", F_B)
        r += 1
        m0 = r
        for g, k, q in mats:
            if g == "A":
                celda(ws, f"A{r}", "", F_N, border=BOX)
                celda(ws, f"B{r}", "Accesorios y piezas especiales (codos, tees, adaptadores, solvente)", F_N, border=BOX)
                celda(ws, f"C{r}", "%", F_N, border=BOX, align=Alignment(horizontal="center"))
                celda(ws, f"D{r}", q, F_N, QTY, border=BOX)
                celda(ws, f"E{r}", f"=SUM(F{m0}:F{r - 1})" if r > m0 else 0, F_N, MONEY, border=BOX)
                celda(ws, f"F{r}", f"=D{r}/100*E{r}", F_N, MONEY, border=BOX)
            else:
                it = cat.items[k]
                fi = fila_insumo[k]
                celda(ws, f"A{r}", k, F_N, border=BOX)
                celda(ws, f"B{r}", it.descripcion, F_N, border=BOX)
                celda(ws, f"C{r}", it.unidad, F_N, border=BOX, align=Alignment(horizontal="center"))
                celda(ws, f"D{r}", q, F_N, QTY4, border=BOX)
                celda(ws, f"E{r}", f"='LISTADO DE INSUMOS'!F{fi}", F_N, MONEY, border=BOX)
                celda(ws, f"F{r}", f"=D{r}*E{r}", F_N, MONEY, border=BOX)
            r += 1
        r_mat = r
        etiqueta(ws, r, "Subtotal materiales")
        celda(ws, f"F{r}", f"=SUM(F{m0}:F{r - 1})" if r > m0 else 0, F_B, MONEY, border=BOX)
        r += 1
        r_eq = None
        if eqs:
            celda(ws, f"A{r}", "EQUIPOS", F_B)
            r += 1
            e0 = r
            for g, k, q in eqs:
                it = cat.items[k]
                celda(ws, f"A{r}", k, F_N, border=BOX)
                celda(ws, f"B{r}", it.descripcion, F_N, border=BOX)
                celda(ws, f"C{r}", it.unidad, F_N, border=BOX, align=Alignment(horizontal="center"))
                celda(ws, f"D{r}", q, F_N, QTY4, border=BOX)
                celda(ws, f"E{r}", f"='LISTADO DE INSUMOS'!F{fila_insumo[k]}", F_N, MONEY, border=BOX)
                celda(ws, f"F{r}", f"=D{r}*E{r}", F_N, MONEY, border=BOX)
                r += 1
            r_eq = r
            etiqueta(ws, r, "Subtotal equipos")
            celda(ws, f"F{r}", f"=SUM(F{e0}:F{r - 1})", F_B, MONEY, border=BOX)
            r += 1
        r_itb = r
        base_itb = f"F{r_mat}" + (f"+F{r_eq}" if r_eq else "")
        etiqueta(ws, r, "ITBIS 18 % (materiales y equipos)")
        celda(ws, f"F{r}", f"=({base_itb})*{ITBIS}", F_B, MONEY, border=BOX)
        r += 1
        celda(ws, f"A{r}", "MANO DE OBRA", F_B)
        celda(ws, f"B{r}", f"Rendimiento: {p.apu.rendimiento:,.2f} {f.unidad}/día · Cuadrilla: {p.apu.cuadrilla}", F_S)
        r += 1
        o0 = r
        for g, k, q in mos:
            celda(ws, f"A{r}", "MO", F_N, border=BOX)
            celda(ws, f"B{r}", k, F_N, border=BOX)
            celda(ws, f"C{r}", "día", F_N, border=BOX, align=Alignment(horizontal="center"))
            celda(ws, f"D{r}", q, F_N, QTY4, border=BOX)
            celda(ws, f"E{r}", f"='LISTADO DE MANO DE OBRA'!F{fila_mo[k]}", F_N, MONEY, border=BOX)
            celda(ws, f"F{r}", f"=D{r}*E{r}", F_N, MONEY, border=BOX)
            r += 1
        r_mo = r
        etiqueta(ws, r, "Subtotal mano de obra")
        celda(ws, f"F{r}", f"=SUM(F{o0}:F{r - 1})" if r > o0 else 0, F_B, MONEY, border=BOX)
        r += 1
        r_her = r
        etiqueta(ws, r, "Herramientas (3 % de la MO)")
        celda(ws, f"F{r}", f"=F{r_mo}*{HERRAMIENTAS}", F_B, MONEY, border=BOX)
        r += 1
        partes = [f"F{r_mat}", f"F{r_itb}", f"F{r_mo}", f"F{r_her}"] + ([f"F{r_eq}"] if r_eq else [])
        ws.merge_cells(f"B{r}:E{r}")
        celda(ws, f"B{r}", f"PRECIO UNITARIO ({f.unidad})", F_B, fill=FILL_H, align=Alignment(horizontal="right"))
        celda(ws, f"F{r}", f"=ROUND({'+'.join(partes)},2)", F_B, MONEY, fill=FILL_H, border=BOX)
        fila_pu.append((r, r_mat, r_eq, r_itb, r_mo, r_her))
        r += 2
    for col, w in zip("ABCDEF", [15, 56, 8, 11, 15, 16]):
        ws.column_dimensions[col].width = w
    pie_pagina(ws)

    # ---------------- PRESUPUESTO
    ws = ws_p
    r = encabezado(ws, "PRESUPUESTO DE OFERTA", lote, nombre, 7)
    celda(ws, f"A{r - 1}", f"Fecha: {FECHA}", F_N)
    cab = ["No.", "Descripción", "Cantidad", "Unidad", "P.U. RD$", "Valor RD$", "Subtotal RD$"]
    for j, t in enumerate(cab, 1):
        celda(ws, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center", vertical="center"))
    hdr = r
    r += 1
    fila_val = []
    caps = []   # (fila_cap, primera, ultima)
    k = 0
    filas_partida = []
    for fl in lst.filas:
        if fl.tipo == "capitulo":
            if caps and caps[-1][2] is None:
                caps[-1] = (caps[-1][0], caps[-1][1], r - 1)
            celda(ws, f"A{r}", fl.item, F_B, fill=FILL_C, border=BOX)
            celda(ws, f"B{r}", fl.descripcion, F_B, fill=FILL_C, border=BOX, align=Alignment(wrap_text=True))
            for col in "CDEFG":
                celda(ws, f"{col}{r}", None, F_B, fill=FILL_C, border=BOX)
            caps.append((r, r + 1, None))
            r += 1
            continue
        p = partidas[k]
        rp = fila_pu[k][0]
        celda(ws, f"A{r}", fl.item, F_N, border=BOX)
        celda(ws, f"B{r}", fl.descripcion, F_N, border=BOX, align=Alignment(wrap_text=True, vertical="top"))
        celda(ws, f"C{r}", fl.cantidad, F_N, QTY, border=BOX)
        celda(ws, f"D{r}", fl.unidad, F_N, border=BOX, align=Alignment(horizontal="center"))
        celda(ws, f"E{r}", f"='ANALISIS DE COSTOS'!F{rp}", F_N, MONEY, border=BOX)
        celda(ws, f"F{r}", f"=ROUND(C{r}*E{r},2)", F_N, MONEY, border=BOX)
        celda(ws, f"G{r}", None, F_N, border=BOX)
        filas_partida.append(r)
        fila_val.append(r)
        k += 1
        r += 1
    if caps and caps[-1][2] is None:
        caps[-1] = (caps[-1][0], caps[-1][1], r - 1)
    for fc, a, b in caps:
        if b >= a:
            celda(ws, f"G{fc}", f"=SUM(F{a}:F{b})", F_B, MONEY, fill=FILL_C, border=BOX)
    r_dir = r
    ws.merge_cells(f"A{r}:E{r}")
    celda(ws, f"A{r}", "SUB-TOTAL GASTOS DIRECTOS", F_B, fill=FILL_H, border=BOX)
    celda(ws, f"F{r}", f"=ROUND(SUM(F{hdr + 1}:F{r - 1}),2)", F_B, MONEY, fill=FILL_H, border=BOX)
    celda(ws, f"G{r}", f"=F{r}", F_B, MONEY, fill=FILL_H, border=BOX)
    r += 2
    celda(ws, f"B{r}", "GASTOS INDIRECTOS", F_B)
    r += 1
    i0 = r
    r_dt = None
    r_itbis = []
    for it in lst.indirectos:
        celda(ws, f"B{r}", it.nombre, F_N, border=BOX)
        if it.porcentaje is not None and "ITBIS" not in it.nombre.upper():
            celda(ws, f"C{r}", it.porcentaje, F_N, "0.0%", border=BOX)
            celda(ws, f"F{r}", f"=ROUND($F${r_dir}*C{r},2)", F_N, MONEY, border=BOX)
            if r_dt is None and ("DIRECC" in it.nombre.upper() or "RESPONSABILIDAD" in it.nombre.upper()):
                r_dt = r
        elif it.porcentaje is not None:
            celda(ws, f"C{r}", it.porcentaje, F_N, "0.0%", border=BOX)
            r_itbis.append(r)
        else:
            celda(ws, f"D{r}", "P.A.", F_N, border=BOX, align=Alignment(horizontal="center"))
            celda(ws, f"F{r}", extras.get(it.nombre, it.monto or 0.0), F_N, MONEY, border=BOX)
        r += 1
    for ri in r_itbis:
        celda(ws, f"D{ri}", "s/ Dir. Téc.", F_S, border=BOX)
        celda(ws, f"F{ri}", f"=ROUND(F{r_dt}*C{ri},2)", F_N, MONEY, border=BOX)
    r_ind = r
    ws.merge_cells(f"A{r}:E{r}")
    celda(ws, f"A{r}", "SUB-TOTAL GASTOS INDIRECTOS", F_B, fill=FILL_H, border=BOX)
    celda(ws, f"F{r}", f"=SUM(F{i0}:F{r - 1})", F_B, MONEY, fill=FILL_H, border=BOX)
    celda(ws, f"G{r}", f"=F{r}", F_B, MONEY, fill=FILL_H, border=BOX)
    r += 2
    r_tot = r
    ws.merge_cells(f"A{r}:E{r}")
    celda(ws, f"A{r}", "TOTAL GENERAL DEL PRESUPUESTO RD$", F_TIT, fill=FILL_H, border=BOX)
    celda(ws, f"G{r}", f"=ROUND(G{r_dir}+G{r_ind},2)", F_TIT, MONEY, fill=FILL_H, border=BOX)
    r = firma(ws, r + 1, "A", "G")
    for col, w in zip("ABCDEFG", [9, 58, 11, 7, 13, 15, 16]):
        ws.column_dimensions[col].width = w
    ws.print_title_rows = f"{hdr}:{hdr}"
    pie_pagina(ws)

    # ---------------- RESUMEN DE ANALISIS
    ws = ws_r
    r = encabezado(ws, "LISTADO RESUMEN DE ANÁLISIS DE COSTOS", lote, nombre, 7)
    cab = ["No.", "Descripción", "Unidad", "Materiales y equipos (incl. ITBIS) RD$", "Mano de obra y herramientas RD$",
           "Precio unitario RD$", "Rendimiento (ud/día)"]
    for j, t in enumerate(cab, 1):
        celda(ws, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    ws.row_dimensions[r].height = 30
    r += 1
    for p, (rp, rm, re_, ri, rmo, rh) in zip(partidas, fila_pu):
        a = "'ANALISIS DE COSTOS'!"
        celda(ws, f"A{r}", p.fila.item, F_N, border=BOX)
        celda(ws, f"B{r}", p.fila.descripcion, F_N, border=BOX, align=Alignment(wrap_text=True))
        celda(ws, f"C{r}", p.fila.unidad, F_N, border=BOX, align=Alignment(horizontal="center"))
        me = f"{a}F{rm}+{a}F{ri}" + (f"+{a}F{re_}" if re_ else "")
        celda(ws, f"D{r}", f"={me}", F_N, MONEY, border=BOX)
        celda(ws, f"E{r}", f"={a}F{rmo}+{a}F{rh}", F_N, MONEY, border=BOX)
        celda(ws, f"F{r}", f"={a}F{rp}", F_B, MONEY, border=BOX)
        celda(ws, f"G{r}", p.apu.rendimiento, F_N, QTY, border=BOX)
        r += 1
    for col, w in zip("ABCDEFG", [9, 56, 8, 16, 16, 15, 12]):
        ws.column_dimensions[col].width = w
    firma(ws, r, "A", "G")
    pie_pagina(ws)

    # ---------------- RENDIMIENTOS (coherente con la MO de los análisis)
    ws = ws_n
    r = encabezado(ws, "TABLA DE RENDIMIENTOS Y MANO DE OBRA POR PARTIDA", lote, nombre, 8)
    cab = ["No.", "Descripción", "Cantidad", "Unidad", "Rendimiento (ud/día)", "Cuadrilla",
           "Días-cuadrilla", "Jornales totales"]
    for j, t in enumerate(cab, 1):
        celda(ws, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    r += 1
    for p in partidas:
        if not any(g == "O" for g, _, _ in p.lineas):
            continue
        jornales = sum(q for g, _, q in p.lineas if g == "O") * p.fila.cantidad
        celda(ws, f"A{r}", p.fila.item, F_N, border=BOX)
        celda(ws, f"B{r}", p.fila.descripcion, F_N, border=BOX, align=Alignment(wrap_text=True))
        celda(ws, f"C{r}", p.fila.cantidad, F_N, QTY, border=BOX)
        celda(ws, f"D{r}", p.fila.unidad, F_N, border=BOX, align=Alignment(horizontal="center"))
        celda(ws, f"E{r}", p.apu.rendimiento, F_N, QTY, border=BOX)
        celda(ws, f"F{r}", p.apu.cuadrilla, F_S, border=BOX, align=Alignment(wrap_text=True))
        celda(ws, f"G{r}", f"=C{r}/E{r}", F_N, QTY, border=BOX)
        celda(ws, f"H{r}", round(jornales, 2), F_N, QTY, border=BOX)
        r += 1
    for col, w in zip("ABCDEFGH", [9, 50, 11, 7, 12, 30, 12, 12]):
        ws.column_dimensions[col].width = w
    firma(ws, r, "A", "H")
    pie_pagina(ws, horizontal=True)

    # ---------------- CRONOGRAMA físico-financiero (semanal)
    ws = ws_c
    ncol = 6 + semanas
    r = encabezado(ws, f"CRONOGRAMA FÍSICO-FINANCIERO DE EJECUCIÓN ({semanas} SEMANAS)", lote, nombre, ncol)
    cab = ["No.", "Descripción", "Valor RD$", "Inicio (sem.)", "Duración (sem.)", "% del total"]
    cab += [f"S{s}" for s in range(1, semanas + 1)]
    for j, t in enumerate(cab, 1):
        celda(ws, f"{get_column_letter(j)}{r}", t, F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    hdr_c = r
    r += 1
    prog = programar(partidas, semanas)
    c0 = r
    for p, fv, (ini, dur) in zip(partidas, fila_val, prog):
        celda(ws, f"A{r}", p.fila.item, F_S, border=BOX)
        celda(ws, f"B{r}", p.fila.descripcion, F_S, border=BOX)
        celda(ws, f"C{r}", f"=PRESUPUESTO!F{fv}", F_S, MONEY, border=BOX)
        celda(ws, f"D{r}", ini, F_S, border=BOX, align=Alignment(horizontal="center"))
        celda(ws, f"E{r}", dur, F_S, border=BOX, align=Alignment(horizontal="center"))
        celda(ws, f"F{r}", f"=C{r}/PRESUPUESTO!$F${r_dir}", F_S, "0.00%", border=BOX)
        for s in range(1, semanas + 1):
            col = get_column_letter(6 + s)
            activo = ini <= s < ini + dur
            celda(ws, f"{col}{r}", f"=IF(AND({s}>=$D{r},{s}<$D{r}+$E{r}),$C{r}/$E{r},0)", F_S, '#,##0;;', border=BOX,
                  fill=PatternFill("solid", fgColor="9DC3E6") if activo else None)
        r += 1
    c1 = r - 1
    celda(ws, f"B{r}", "Costo directo por semana", F_B)
    for s in range(1, semanas + 1):
        col = get_column_letter(6 + s)
        celda(ws, f"{col}{r}", f"=SUM({col}{c0}:{col}{c1})", F_B, '#,##0', border=BOX)
    rs = r
    r += 1
    celda(ws, f"B{r}", "Avance físico-financiero semanal %", F_B)
    for s in range(1, semanas + 1):
        col = get_column_letter(6 + s)
        celda(ws, f"{col}{r}", f"={col}{rs}/PRESUPUESTO!$F${r_dir}", F_B, "0.0%", border=BOX)
    r += 1
    celda(ws, f"B{r}", "Avance acumulado %", F_B)
    for s in range(1, semanas + 1):
        col = get_column_letter(6 + s)
        prev = f"+{get_column_letter(5 + s)}{r}" if s > 1 else ""
        celda(ws, f"{col}{r}", f"={col}{r - 1}{prev}", F_B, "0.0%", border=BOX)
    r_acum = r
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["C"].width = 13
    for col in "DEF":
        ws.column_dimensions[col].width = 8
    for s in range(1, semanas + 1):
        ws.column_dimensions[get_column_letter(6 + s)].width = 9
    ws.freeze_panes = ws[f"G{hdr_c + 1}"]
    ws.print_title_rows = f"{hdr_c}:{hdr_c}"
    firma(ws, r + 1, "A", get_column_letter(ncol))
    pie_pagina(ws, horizontal=True)

    # ---------------- FLUJO DE CAJA (mensual)
    ws = ws_f
    meses = math.ceil(semanas / 4)
    r = encabezado(ws, "FLUJO DE CAJA PARA LA EJECUCIÓN", lote, nombre, meses + 3)
    celda(ws, f"A{r}", "Concepto", F_B, fill=FILL_H, border=BOX)
    celda(ws, f"B{r}", "Inicio", F_B, fill=FILL_H, border=BOX, align=Alignment(horizontal="center"))
    for mth in range(1, meses + 1):
        celda(ws, f"{get_column_letter(2 + mth)}{r}", f"Mes {mth}", F_B, fill=FILL_H, border=BOX,
              align=Alignment(horizontal="center"))
    celda(ws, f"{get_column_letter(meses + 3)}{r}", "Total", F_B, fill=FILL_H, border=BOX)
    r += 1
    tot = f"PRESUPUESTO!$G${r_tot}"
    dirc = f"PRESUPUESTO!$F${r_dir}"

    def fila_flujo(etiqueta, inicio, por_mes, negrita=False):
        nonlocal r
        f_ = F_B if negrita else F_N
        celda(ws, f"A{r}", etiqueta, f_, border=BOX)
        celda(ws, f"B{r}", inicio, f_, MONEY, border=BOX)
        for mth in range(1, meses + 1):
            celda(ws, f"{get_column_letter(2 + mth)}{r}", por_mes(mth), f_, MONEY, border=BOX)
        celda(ws, f"{get_column_letter(meses + 3)}{r}", f"=SUM(B{r}:{get_column_letter(meses + 2)}{r})", f_, MONEY,
              border=BOX)
        r += 1
        return r - 1

    def semanas_mes(mth):
        a = 4 * (mth - 1) + 1
        b = min(4 * mth, semanas)
        return f"SUM(CRONOGRAMA!{get_column_letter(6 + a)}{rs}:CRONOGRAMA!{get_column_letter(6 + b)}{rs})"

    celda(ws, f"A{r}", "Avance de obra (valor directo ejecutado)", F_B)
    r += 1
    r_av = fila_flujo("Costo directo ejecutado", 0, lambda m: f"={semanas_mes(m)}")
    r_pct = fila_flujo("Avance del mes %", 0, lambda m: f"={get_column_letter(2 + m)}{r_av}/{dirc}")
    ws[f"B{r_pct}"].number_format = "0.0%"
    for mth in range(1, meses + 2):
        ws[f"{get_column_letter(1 + mth)}{r_pct}"].number_format = "0.0%"
    celda(ws, f"A{r}", "INGRESOS", F_B, fill=FILL_C)
    r += 1
    r_ant = fila_flujo("Anticipo (30 % MIPYME)", f"=ROUND({tot}*0.3,2)", lambda m: 0)
    r_cub = fila_flujo("Cubicaciones (avance x total, menos amortización 30 %)", 0,
                       lambda m: f"=ROUND({get_column_letter(2 + m)}{r_pct}*{tot}*0.7,2)")
    r_ing = fila_flujo("Total ingresos", f"=B{r_ant}+B{r_cub}",
                       lambda m: f"={get_column_letter(2 + m)}{r_ant}+{get_column_letter(2 + m)}{r_cub}", True)
    celda(ws, f"A{r}", "EGRESOS", F_B, fill=FILL_C)
    r += 1
    r_egd = fila_flujo("Costos directos (materiales, equipos y mano de obra)", 0,
                       lambda m: f"={get_column_letter(2 + m)}{r_av}")
    ind_op = f"(PRESUPUESTO!$G${r_ind}-PRESUPUESTO!$F${r_dt})"
    r_egi = fila_flujo("Gastos indirectos de obra, seguros y fianzas", f"=ROUND({ind_op}*0.15,2)",
                       lambda m: f"=ROUND({ind_op}*0.85*{get_column_letter(2 + m)}{r_pct},2)")
    r_ret = fila_flujo("Retenciones de ley sobre cubicaciones (CODIA, Ley 6-86, ISR)", 0,
                       lambda m: f"=ROUND({get_column_letter(2 + m)}{r_cub}*0.061,2)")
    r_egr = fila_flujo("Total egresos", f"=B{r_egd}+B{r_egi}+B{r_ret}",
                       lambda m: "=" + "+".join(f"{get_column_letter(2 + m)}{x}" for x in (r_egd, r_egi, r_ret)), True)
    r_neto = fila_flujo("Flujo neto del período", f"=B{r_ing}-B{r_egr}",
                        lambda m: f"={get_column_letter(2 + m)}{r_ing}-{get_column_letter(2 + m)}{r_egr}", True)
    celda(ws, f"A{r}", "Saldo acumulado", F_B, fill=FILL_H, border=BOX)
    celda(ws, f"B{r}", f"=B{r_neto}", F_B, MONEY, fill=FILL_H, border=BOX)
    for mth in range(1, meses + 1):
        col = get_column_letter(2 + mth)
        celda(ws, f"{col}{r}", f"={get_column_letter(1 + mth)}{r}+{col}{r_neto}", F_B, MONEY, fill=FILL_H, border=BOX)
    r += 1
    celda(ws, f"A{r + 1}", "Las cubicaciones se presentan mensualmente; la retención del 5 % de ISR, 1 % Ley 6-86 y "
                           "0.1 % CODIA se aplica sobre cada pago.", F_S)
    ws.column_dimensions["A"].width = 52
    for mth in range(0, meses + 2):
        ws.column_dimensions[get_column_letter(2 + mth)].width = 15
    firma(ws, r + 2, "A", get_column_letter(meses + 3))
    pie_pagina(ws, horizontal=True)

    os.makedirs(os.path.dirname(salida_xlsx), exist_ok=True)
    wb.save(salida_xlsx)
    return {"fila_total": r_tot, "fila_directo": r_dir}


# --------------------------------------------------------- programación
FINALES = ("Pintura deportiva", "Demarcación", "Piso deportivo", "Superficie deportiva", "Tablero",
           "Estructura de baloncesto", "Malla de voleibol", "Parales", "Limpieza continua")


def programar(partidas, semanas):
    """Asigna semana de inicio y duración a cada partida (secuencia por capítulo con traslape)."""
    n = len(partidas)
    out = []
    for i, p in enumerate(partidas):
        frac = i / max(1, n - 1)
        if p.apu.tipo.startswith("Limpieza continua"):
            out.append((1, semanas))
            continue
        if p.apu.tipo.startswith(("Replanteo", "Letrero", "Caseta", "Cierre provisional", "Control topogr")):
            out.append((1, 1 if "Control" not in p.apu.tipo else semanas))
            continue
        dias = 0.0
        if p.apu.rendimiento:
            dias = p.fila.cantidad / p.apu.rendimiento
        dur = max(1, min(6, math.ceil(dias / 6 / 2)))   # 2 cuadrillas, 6 días/semana
        if p.apu.tipo.startswith(FINALES):
            ini = max(1, semanas - dur - 1)
        else:
            ini = 1 + int(round(frac * (semanas - 3)))
        ini = min(ini, semanas - dur + 1)
        out.append((max(1, ini), dur))
    return out


# --------------------------------------------------------- control interno
def control(partidas, lst, cat, fz, directo, total, referencia, objetivo, extras, ruta):
    wb = Workbook()
    ws = wb.active
    ws.title = "CONTROL"
    d0, t0 = calcular(partidas, lst, cat, 0.0, extras)
    calcular(partidas, lst, cat, fz, extras)
    filas = [
        ("USO INTERNO - NO ENTREGAR", ""),
        ("Presupuesto de referencia del lote", referencia),
        ("Objetivo (% de la referencia)", objetivo),
        ("Total ofertado", total),
        ("% de la referencia", total / referencia),
        ("Mínimo sin indicio de temeridad (98 %)", referencia * 0.98),
        ("Factor de transporte/ubicación aplicado", fz),
        ("Costo directo a precios base (ConstruCosto SD + MO)", d0),
        ("Total a precios base", t0),
        ("Costo directo ofertado", directo),
        ("Margen bruto estimado sobre costo base (oferta - total base)", total - t0),
    ]
    for i, (a, b) in enumerate(filas, 1):
        ws[f"A{i}"] = a
        ws[f"B{i}"] = b
    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 18
    ws2 = wb.create_sheet("PARTIDAS")
    ws2.append(["No.", "Descripción", "Unidad", "Cantidad", "Tipo de análisis", "P.U. ofertado", "Valor"])
    for p in partidas:
        ws2.append([p.fila.item, p.fila.descripcion, p.fila.unidad, p.fila.cantidad, p.apu.tipo, p.pu,
                    r2(p.pu * p.fila.cantidad)])
    wb.save(ruta)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("listado")
    ap.add_argument("--lote", required=True)
    ap.add_argument("--nombre", required=True)
    ap.add_argument("--referencia", type=float, required=True)
    ap.add_argument("--objetivo", type=float, default=0.986)
    ap.add_argument("--semanas", type=int, default=16)
    ap.add_argument("--salida", required=True)
    a = ap.parse_args()

    lst = listado.leer(a.listado)
    cat = Catalogo()
    partidas = preparar(lst, cat)
    extras = {it.nombre: 85000.0 for it in lst.indirectos
              if it.porcentaje is None and "CALIDAD" in it.nombre.upper()}
    meta = a.referencia * a.objetivo
    fz, (directo, total) = calibrar(partidas, lst, cat, meta, extras)
    base = os.path.join(a.salida, f"LOTE {a.lote} - OFERTA ECONOMICA LANTANAS.xlsx")
    construir(lst, partidas, cat, fz, a.lote, a.nombre, extras, a.semanas, base)
    ctrl = os.path.join(a.salida, "CONTROL INTERNO (USO INTERNO, NO ENTREGAR)",
                        f"LOTE {a.lote} - CONTROL INTERNO.xlsx")
    os.makedirs(os.path.dirname(ctrl), exist_ok=True)
    control(partidas, lst, cat, fz, directo, total, a.referencia, a.objetivo, extras, ctrl)
    print(f"Lote {a.lote}: partidas={len(partidas)} factor={fz:.4%} directo={directo:,.2f} total={total:,.2f} "
          f"({total / a.referencia:.3%} de la referencia)")


if __name__ == "__main__":
    main()
