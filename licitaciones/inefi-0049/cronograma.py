"""Cronograma esquemático de ejecución, tabla de rendimientos y recursos por lote,
en el formato de las ofertas anteriores de LANTANAS (DIE-CCC-LPN-2026-0004).

Lee el resumen del lote que deja oferta.py (--json) y produce:
  2_CRONOGRAMA/LOTE N - CRONOGRAMA Y RENDIMIENTOS LANTANAS.xlsx   (9 hojas)
  2_CRONOGRAMA/LOTE N - CRONOGRAMA ESQUEMATICO LANTANAS.xml       (MS Project, MSPDI)
y devuelve el avance mensual valorizado para el flujo de caja.

Las duraciones salen de las cantidades del listado y de la mano de obra de los
análisis (jornales por unidad). Los recursos quedan nivelados: ningún oficio supera
la capacidad máxima declarada en la hoja de recursos.
"""
from __future__ import annotations

import datetime as dt
import json
import math
import os
import sys
from xml.sax.saxutils import escape

import openpyxl

import firma_hf
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from oferta import (BOX, CENTRO, F_HD, FILL_AZ, FILL_CL, IZQ, OBJETO, OFERENTE, PROCESO, INSTITUCION,
                    anchos, membrete, pie, put)

HORAS_DIA = 8
DIAS_SEMANA = 6                      # lunes a sábado
FERIADOS = {dt.date(2027, 2, 27), dt.date(2027, 3, 26), dt.date(2027, 5, 1), dt.date(2027, 5, 27),
            dt.date(2027, 8, 16), dt.date(2027, 9, 24), dt.date(2027, 11, 6), dt.date(2027, 12, 25)}
INICIO = dt.date(2027, 3, 1)         # firma 16/02/2027 (Enmienda 1) + anticipo (≤ 10 días hábiles)
DIAS_ES = ["lun", "mar", "mié", "jue", "vie", "sáb", "dom"]
F_GANTT = PatternFill("solid", fgColor="2E75B6")
F_CRIT = PatternFill("solid", fgColor="C00000")
F_RES = PatternFill("solid", fgColor="1F4E79")
F_N = Font(name="Arial", size=9)
F_B = Font(name="Arial", size=9, bold=True)

CORTO = {"Maestro de obra": "Maestro (MA)", "Topógrafo": "Topógrafo (MA)", "Albañil": "Albañil (T1)",
         "Varillero": "Varillero (T1)", "Carpintero": "Carpintero (T1)", "Plomero": "Plomero (T1)",
         "Electricista": "Electricista (T1)", "Soldador estructurista": "Soldador (T1)",
         "Operador de equipo": "Operador (T1)", "Ceramista": "Ceramista (T1)", "Pintor": "Pintor (T2)",
         "Montador / techador": "Montador (T2)", "Ayudante": "Ayudante (AY)", "Cadenero": "Peón (PE)",
         "Jardinero": "Jardinero (PE)"}


# ------------------------------------------------------------------ calendario
def es_laborable(d: dt.date) -> bool:
    return d.weekday() < DIAS_SEMANA and d not in FERIADOS


def dias_laborables(desde: dt.date, n: int) -> list[dt.date]:
    out, d = [], desde
    while len(out) < n:
        if es_laborable(d):
            out.append(d)
        d += dt.timedelta(days=1)
    return out


def fmt_fecha(d: dt.date) -> str:
    return f"{DIAS_ES[d.weekday()]} {d:%d/%m/%Y}"


def dias_txt(n: int) -> str:
    return f"{n} día" if n == 1 else f"{n} días"


# ------------------------------------------------------------------ programación
class Tarea:
    def __init__(self, uid, p, cap_idx):
        self.uid = uid
        self.p = p
        self.cap = cap_idx
        self.item = p["item"]
        self.nombre = p["descripcion"]
        self.ud = p["unidad"]
        self.valor = round(p["cantidad"] * p["pu"], 2)
        self.jornales = {o: p["cantidad"] * q for o, q in p["mo"] if q > 0}
        self.dur = 1
        self.ini = 0              # índice de día laborable (0 = primer día)
        self.pred: list[tuple[int, str, int]] = []
        self.holgura = 0
        self.continua = p["tipo"].startswith(("Limpieza continua", "Control topogr", "Mantenimiento"))

    @property
    def fin(self):
        return self.ini + self.dur - 1

    def personas(self):
        return {o: max(1, math.ceil(j / self.dur - 1e-9)) for o, j in self.jornales.items()}

    def cuadrilla_base(self):
        """Cuadrilla por día que resulta del rendimiento del análisis (1 cuadrilla)."""
        r = self.p["rendimiento"] or 0
        if r <= 0:
            return {o: 1 for o in self.jornales}
        return {o: max(1, round(q * r)) if q * r >= 0.5 else 1 for o, q in self.p["mo"] if q > 0}


TOPE = {"Maestro de obra": 1, "Topógrafo": 1, "Cadenero": 2, "Ayudante": 8}


def duracion_minima(t: Tarea, max_cuadrillas: int) -> int:
    r = t.p["rendimiento"] or 0
    if not t.jornales:
        return 1
    if r > 0:
        d = t.p["cantidad"] / (r * max_cuadrillas)
    else:
        d = sum(t.jornales.values()) / (4 * max_cuadrillas)
    # nivelación: ningún oficio supera su tope de personas por partida
    for o, j in t.jornales.items():
        d = max(d, j / (TOPE.get(o, 4) * max(1, max_cuadrillas // 2)))
    return max(1, math.ceil(d - 1e-9))


def programar(d, plazo_dias):
    filas = d["filas"]
    partidas = iter(d["partidas"])
    caps, tareas = [], []
    cap = None
    for f in filas:
        if f["tipo"] == "capitulo":
            cap = len(caps)
            caps.append({"item": f["item"], "nombre": f["descripcion"], "tareas": []})
        else:
            p = next(partidas)
            if cap is None:
                caps.append({"item": "", "nombre": "TRABAJOS", "tareas": []})
                cap = 0
            t = Tarea(len(tareas), p, cap)
            caps[cap]["tareas"].append(t)
            tareas.append(t)
    caps = [c for c in caps if c["tareas"]]
    for i, c in enumerate(caps):
        for t in c["tareas"]:
            t.cap = i

    CAP_BASE = {"Maestro de obra": 1, "Topógrafo": 1, "Cadenero": 2, "Ayudante": 6}

    def armar(ncuad, alfa, m):
        """Programación serie con nivelación de recursos: cada partida empieza cuando su
        antecesora lleva un tramo alfa de su duración y hay personal disponible del oficio."""
        cap = {}
        uso: dict[str, dict[int, int]] = {}
        for t in tareas:
            t.dur = plazo_dias if t.continua else min(duracion_minima(t, ncuad), max(1, plazo_dias // 3))
            t.pred = []
        prev = None
        for t in tareas:
            if t.continua:
                t.ini = 0
                continue
            es = 0 if prev is None else prev.ini + int(alfa * prev.dur)
            pers = t.personas()
            s0 = es
            while True:
                ok = True
                for o, n in pers.items():
                    c = max(n, int(round(CAP_BASE.get(o, 3) * m)))
                    u = uso.setdefault(o, {})
                    if any(u.get(k, 0) + n > c for k in range(s0, s0 + t.dur)):
                        ok = False
                        break
                if ok:
                    break
                s0 += 1
            t.ini = s0
            for o, n in pers.items():
                u = uso.setdefault(o, {})
                for k in range(s0, s0 + t.dur):
                    u[k] = u.get(k, 0) + n
            if prev is not None:
                t.pred = [(prev.uid, "SS", s0 - prev.ini)]
            prev = t
        return max(t.fin for t in tareas if not t.continua)

    meta = plazo_dias - 6
    mejor = None
    for ncuad in (1, 2, 3, 4):
        for m in (1, 1.5, 2, 2.5, 3, 4, 5, 6, 8):
            if armar(ncuad, 0.35, m) <= meta:
                mejor = (ncuad, 0.35, m)
                break
        if mejor:
            break
    if mejor is None:
        mejor = (4, 0.0, 10)
    armar(*mejor)
    # limpieza final y entrega al final
    fin_obra = max(t.fin for t in tareas if not t.continua)
    for t in tareas:
        if t.continua:
            t.dur = fin_obra + 2
    # holguras (CPM simplificado: margen hasta el fin del proyecto o hasta el sucesor)
    fin_proy = max(t.fin for t in tareas) + 1
    suc = {t.uid: [] for t in tareas}
    for t in tareas:
        for u, typ, lag in t.pred:
            suc[u].append((t, typ, lag))
    for t in reversed(tareas):
        if not suc[t.uid]:
            t.holgura = fin_proy - 1 - t.fin
        else:
            t.holgura = min(s.ini - lag - t.ini + s.holgura for s, typ, lag in suc[t.uid])
            t.holgura = max(0, min(t.holgura, fin_proy - 1 - t.fin))
    return caps, tareas, fin_proy, mejor


# ------------------------------------------------------------------ hojas
def titulo(ws, txt, lote, centro, ncols):
    last = get_column_letter(ncols)
    filas = [(txt, Font(name="Arial", size=14, bold=True, color="1F4E79")),
             (f"OFERENTE: {OFERENTE}", Font(name="Arial", size=10, bold=True)),
             (f"{PROCESO} · LOTE {lote} – {centro.upper()}", Font(name="Arial", size=10, bold=True, color="404040")),
             (OBJETO, Font(name="Arial", size=9, color="595959"))]
    for i, (t, f) in enumerate(filas, start=1):
        ws.merge_cells(f"A{i}:{last}{i}")
        put(ws, f"A{i}", t, f, align=Alignment(horizontal="center", vertical="center"))


def libro(d, plazo_sem, salida, firma=None):
    lote, centro = d["lote"], d["centro"]
    plazo = plazo_sem * DIAS_SEMANA
    caps, tareas, fin_proy, (ncuad, alfa, mcap) = programar(d, plazo)
    cal = dias_laborables(INICIO, max(plazo, fin_proy) + 30)
    fecha = lambda i: cal[i]
    semanas = plazo_sem
    lunes0 = INICIO - dt.timedelta(days=INICIO.weekday())
    oficios = sorted({o for t in tareas for o in t.jornales}, key=lambda o: list(CORTO).index(o))
    # carga diaria por oficio (para la hoja de recursos y la nivelación)
    carga = {o: [0] * (fin_proy + 1) for o in oficios}
    for t in tareas:
        for o, n in t.personas().items():
            for k in range(t.ini, t.fin + 1):
                carga[o][k] += n
    maximo = {o: max(v) for o, v in carga.items()}

    wb = openpyxl.Workbook()
    # ---------------- Portada
    ws = wb.active
    ws.title = "Portada"
    titulo(ws, f"CRONOGRAMA ESQUEMÁTICO DE EJECUCIÓN – LOTE {lote}", lote, centro, 3)
    anchos(ws, [3, 34, 100])
    fin_d = fecha(fin_proy - 1)
    datos = [
        ("Proceso", f"{PROCESO} – Comparación de Precios"),
        ("Entidad contratante", f"{INSTITUCION} – Ministerio de Educación"),
        ("Oferente", OFERENTE),
        ("Lote", f"LOTE {lote} – {centro}"),
        ("Ubicación", d["ubicacion"]),
        ("Documento", "Cronograma esquemático de ejecución, tabla de rendimientos y recursos (Sobre A – Oferta técnica)"),
        ("Alcance", f"Todas las partidas del listado de cantidades del lote ({len(tareas)} partidas)"),
        ("Plazo de ejecución", f"{plazo_sem} semanas ({plazo} días laborables) a partir de la orden de inicio"),
        ("Duración programada", f"{dias_txt(fin_proy)} laborables: {fmt_fecha(INICIO)} – {fmt_fecha(fin_d)}"),
        ("Calendario del proyecto", "Lunes a sábado, 07:30 – 16:30 (8 horas efectivas), excluidos los días feriados de la Ley 139-97"),
        ("Fecha de inicio prevista", f"{fmt_fecha(INICIO)} (firma del contrato y entrega del anticipo)"),
        ("Duración por actividad", "Cantidad del listado ÷ (rendimiento del análisis de costos × número de cuadrillas asignadas)"),
        ("Recursos", "Mano de obra de los análisis de costos unitarios (mismos oficios y jornales por unidad); recursos nivelados"),
        ("Archivo MS Project", f"LOTE {lote} - CRONOGRAMA ESQUEMATICO LANTANAS.xml (formato MSPDI, abre directamente en MS Project)"),
    ]
    for i, (a, b) in enumerate(datos, start=6):
        put(ws, f"B{i}", a, F_HD, fill=FILL_AZ, border=BOX, align=IZQ)
        put(ws, f"C{i}", b, Font(name="Arial", size=10), border=BOX, align=IZQ)
    pie(ws, lote, True)

    # ---------------- Cronograma (Gantt semanal)
    ws = wb.create_sheet("Cronograma")
    titulo(ws, "CRONOGRAMA ESQUEMÁTICO DE EJECUCIÓN – DIAGRAMA DE GANTT", lote, centro, 13 + semanas)
    cols = ["Id", "EDT / Código", "Nombre de tarea", "Ud.", "Duración", "Comienzo", "Fin", "Predecesoras",
            "Sucesoras", "Holgura total (días)", "Crítica", "Recursos asignados (mano de obra, personas/día)"]
    cols = cols[:12]
    anchos(ws, [5, 9, 46, 6, 9, 14, 14, 11, 11, 9, 7, 40] + [4.2] * semanas)
    for i, t in enumerate(cols, start=1):
        put(ws, f"{get_column_letter(i)}6", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    for s in range(semanas):
        c = get_column_letter(13 + s)
        put(ws, f"{c}5", f"S{s + 1}", F_B, align=CENTRO)
        put(ws, f"{c}6", (lunes0 + dt.timedelta(weeks=s)).strftime("%d/%m"), F_HD, fill=FILL_AZ, border=BOX,
            align=Alignment(horizontal="center", vertical="center", text_rotation=90))
    ws.row_dimensions[6].height = 42
    ws.freeze_panes = "D7"
    ws.print_title_rows = "5:6"
    # ids estilo MS Project: 1 resumen, 2 hito inicio, capítulos, tareas, hito fin
    ids, filas_xml = {}, []
    nid = 1
    filas_xml.append(("resumen", None))
    nid += 1
    filas_xml.append(("hito_ini", None))
    nid += 1
    for c in caps:
        filas_xml.append(("cap", c))
        c["id"] = nid
        nid += 1
        for t in c["tareas"]:
            filas_xml.append(("tarea", t))
            ids[t.uid] = nid
            nid += 1
    filas_xml.append(("hito_fin", None))
    id_fin = nid
    suc = {t.uid: [] for t in tareas}
    for t in tareas:
        for u, typ, lag in t.pred:
            suc[u].append((t, typ, lag))

    def rel(u, typ, lag):
        s = f"{ids[u]}{typ if typ != 'FS' else ''}"
        return s + (f"+{lag} días" if lag else "")

    def semana_de(i):
        return (fecha(i) - lunes0).days // 7

    r = 7
    for kind, obj in filas_xml:
        if kind == "resumen":
            vals = [1, "", f"CRONOGRAMA ESQUEMÁTICO – LOTE {lote} – {centro.upper()}", "", dias_txt(fin_proy),
                    fmt_fecha(INICIO), fmt_fecha(fin_d), "", "", 0, "", ""]
            ini, fin, font, fill = 0, fin_proy - 1, F_B, F_RES
        elif kind == "hito_ini":
            vals = [2, "H-1", "   HITO: Inicio de los trabajos (orden de inicio y entrega del anticipo)", "", "0 días",
                    fmt_fecha(INICIO), fmt_fecha(INICIO), "", "", 0, "Sí", ""]
            ini = fin = None
            font, fill = F_B, None
            put(ws, f"M{r}", "◆", F_B, align=CENTRO)
        elif kind == "hito_fin":
            vals = [id_fin, "H-2", "   HITO: Terminación de los trabajos y solicitud de recepción", "", "0 días",
                    fmt_fecha(fin_d), fmt_fecha(fin_d), ";".join(str(ids[t.uid]) for t in tareas if not suc[t.uid]),
                    "", 0, "Sí", ""]
            ini = fin = None
            font, fill = F_B, None
            put(ws, f"{get_column_letter(13 + semana_de(fin_proy - 1))}{r}", "◆", F_B, align=CENTRO)
        elif kind == "cap":
            ini = min(t.ini for t in obj["tareas"])
            fin = max(t.fin for t in obj["tareas"])
            vals = [obj["id"], obj["item"], f"   {obj['nombre']}", "", dias_txt(fin - ini + 1), fmt_fecha(fecha(ini)),
                    fmt_fecha(fecha(fin)), "", "", "", "", ""]
            font, fill = F_B, F_RES
        else:
            t = obj
            ini, fin = t.ini, t.fin
            pred = ";".join(rel(u, typ, lag) for u, typ, lag in t.pred) or "2"
            sucs = ";".join(str(ids[s.uid]) for s, _, _ in suc[t.uid]) or str(id_fin)
            recs = "; ".join(f"{CORTO[o]}[{n}]" for o, n in t.personas().items())
            vals = [ids[t.uid], t.item, f"      {t.nombre}", t.ud, dias_txt(t.dur), fmt_fecha(fecha(ini)),
                    fmt_fecha(fecha(fin)), pred, sucs, t.holgura, "Sí" if t.holgura == 0 else "No", recs]
            font, fill = F_N, (F_CRIT if t.holgura == 0 else F_GANTT)
        for i, v in enumerate(vals, start=1):
            put(ws, f"{get_column_letter(i)}{r}", v, font, border=BOX,
                align=IZQ if i in (3, 12) else Alignment(horizontal="center", vertical="center", wrap_text=True))
        if ini is not None and fill is not None:
            for s in range(semana_de(ini), semana_de(fin) + 1):
                if 0 <= s < semanas:
                    ws.cell(r, 13 + s).fill = fill
        for s in range(semanas):
            ws.cell(r, 13 + s).border = BOX
        r += 1
    put(ws, f"C{r + 1}", "Leyenda:  barra roja = actividad crítica (holgura 0) · barra azul = actividad con holgura · "
                        "barra azul oscuro = resumen · ◆ = hito", Font(name="Arial", size=8, italic=True))
    pie(ws, lote, True)

    # ---------------- Tabla de rendimientos
    ws = wb.create_sheet("Tabla de rendimientos")
    titulo(ws, f"TABLA DE RENDIMIENTOS – LOTE {lote}", lote, centro, 9)
    hdr = ["Código", "Descripción de la partida (listado de cantidades)", "Ud.", "Cantidad",
           "Cuadrilla asignada por día (mano de obra)", "Personas por día", "Rendimiento de la cuadrilla del análisis (UD/día)",
           "Rendimiento programado (UD/día)", "Duración en el cronograma"]
    anchos(ws, [9, 52, 6, 11, 48, 9, 14, 14, 12])
    for i, t in enumerate(hdr, start=1):
        put(ws, f"{get_column_letter(i)}6", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    ws.row_dimensions[6].height = 46
    ws.freeze_panes = "C7"
    ws.print_title_rows = "6:6"
    r = 7
    filas_rend = []
    for c in caps:
        ws.merge_cells(f"A{r}:I{r}")
        put(ws, f"A{r}", f"{c['item']}  {c['nombre']}", F_B, fill=FILL_CL, border=BOX)
        r += 1
        for t in c["tareas"]:
            pers = t.personas()
            cuad = " + ".join(f"{n} {CORTO[o]}" for o, n in pers.items()) or "Subcontrato / suministro"
            rend_prog = round(t.p["cantidad"] / t.dur, 2)
            vals = [t.item, t.nombre, t.ud, t.p["cantidad"], cuad, sum(pers.values()),
                    round(t.p["rendimiento"], 2) if t.p["rendimiento"] else "—", rend_prog, dias_txt(t.dur)]
            for i, v in enumerate(vals, start=1):
                put(ws, f"{get_column_letter(i)}{r}", v, F_N, border=BOX,
                    fmt="#,##0.00" if i in (4, 7, 8) else None,
                    align=IZQ if i in (2, 5) else Alignment(horizontal="center", vertical="center"))
            filas_rend.append({"item": t.item, "descripcion": t.nombre, "ud": t.ud, "cantidad": t.p["cantidad"],
                               "cuadrilla": cuad, "personas": sum(pers.values()), "duracion": t.dur,
                               "inicio": fecha(t.ini).isoformat(), "fin": fecha(t.fin).isoformat(),
                               "mo": {o: round(j, 4) for o, j in t.jornales.items()}})
            r += 1
    pie(ws, lote, True)

    # ---------------- Recursos por partida
    ws = wb.create_sheet("Recursos por partida")
    titulo(ws, f"RECURSOS ASIGNADOS POR PARTIDA (MANO DE OBRA) – LOTE {lote}", lote, centro, 3 + len(oficios) + 2)
    hdr = ["Id", "Código", "Descripción"] + [CORTO[o] for o in oficios] + ["Total personas / día", "Horas-hombre"]
    anchos(ws, [5, 9, 46] + [9] * len(oficios) + [10, 11])
    for i, t in enumerate(hdr, start=1):
        put(ws, f"{get_column_letter(i)}6", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    ws.row_dimensions[6].height = 46
    ws.freeze_panes = "D7"
    ws.print_title_rows = "6:6"
    r = 7
    for t in tareas:
        pers = t.personas()
        vals = [ids[t.uid], t.item, t.nombre] + [pers.get(o, "") for o in oficios] + \
               [sum(pers.values()), round(sum(t.jornales.values()) * HORAS_DIA, 1)]
        for i, v in enumerate(vals, start=1):
            put(ws, f"{get_column_letter(i)}{r}", v, F_N, border=BOX,
                align=IZQ if i == 3 else Alignment(horizontal="center", vertical="center"))
        r += 1
    pie(ws, lote, True)

    # ---------------- Hoja de recursos
    ws = wb.create_sheet("Hoja de recursos")
    titulo(ws, f"HOJA DE RECURSOS – LOTE {lote} (coincide con la lista de personal de los análisis de costos)",
           lote, centro, 9)
    hdr = ["Id", "Nombre del recurso", "Categoría / oficio", "Tipo", "Iniciales", "Grupo",
           "Capacidad máxima (personas por día)", "Calendario base", "Trabajo previsto (horas)"]
    anchos(ws, [5, 22, 52, 9, 9, 13, 14, 30, 13])
    for i, t in enumerate(hdr, start=1):
        put(ws, f"{get_column_letter(i)}6", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    ws.row_dimensions[6].height = 40
    r = 7
    trabajo = {o: round(sum(t.jornales.get(o, 0) for t in tareas) * HORAS_DIA, 1) for o in oficios}
    for i, o in enumerate(oficios, start=1):
        ini = CORTO[o].split("(")[-1].rstrip(")")
        vals = [i, CORTO[o], d["mano_obra"][o]["descripcion"], "Trabajo", ini, "Mano de obra", maximo[o],
                "Estándar LANTANAS (lun–sáb, 8 h)", trabajo[o]]
        for k, v in enumerate(vals, start=1):
            put(ws, f"{get_column_letter(k)}{r}", v, F_N, border=BOX,
                align=IZQ if k in (2, 3, 8) else Alignment(horizontal="center", vertical="center"))
        r += 1
    put(ws, f"B{r}", "TOTAL", F_B, border=BOX)
    put(ws, f"G{r}", f"=SUM(G7:G{r - 1})", F_B, border=BOX, align=Alignment(horizontal="center"))
    put(ws, f"I{r}", f"=SUM(I7:I{r - 1})", F_B, border=BOX, align=Alignment(horizontal="center"))
    pie(ws, lote, True)

    # ---------------- Estadísticas
    ws = wb.create_sheet("Estadísticas")
    titulo(ws, f"ESTADÍSTICAS DEL PROYECTO – LOTE {lote}", lote, centro, 5)
    anchos(ws, [18, 22, 22, 16, 10])
    total_h = round(sum(trabajo.values()), 1)
    tabla = [["", "Comienzo", "Fin"], ["Previsto", fmt_fecha(INICIO), fmt_fecha(fin_d)],
             ["Línea base", fmt_fecha(INICIO), fmt_fecha(fin_d)], ["Real", "ND", "ND"], ["Variación", "0 días", "0 días"],
             [], ["", "Duración", "Trabajo (horas)", "% completado"],
             ["Previsto", dias_txt(fin_proy), total_h, "0 %"], ["Línea base", dias_txt(fin_proy), total_h, ""],
             ["Plazo del pliego", dias_txt(plazo), "", ""], [],
             ["", "Cantidad"], ["Partidas programadas", len(tareas)],
             ["Actividades críticas", sum(1 for t in tareas if t.holgura == 0)],
             ["Recursos de trabajo", len(oficios)], ["Pico de personal (personas/día)",
                                                      max(sum(carga[o][k] for o in oficios) for k in range(fin_proy))]]
    r = 6
    for fila in tabla:
        for i, v in enumerate(fila, start=1):
            hd = (fila and fila[0] == "") or i == 1
            put(ws, f"{get_column_letter(i)}{r}", v, F_B if hd else F_N, border=BOX if v != "" or i > 1 else None,
                fill=FILL_CL if hd and v != "" else None, align=Alignment(horizontal="center" if i > 1 else "left"))
        r += 1
    pie(ws, lote, False)

    # ---------------- Línea base
    ws = wb.create_sheet("Línea base")
    titulo(ws, f"LÍNEA BASE DEL PROYECTO – LOTE {lote}", lote, centro, 7)
    anchos(ws, [5, 9, 52, 11, 15, 15, 11])
    for i, t in enumerate(["Id", "EDT", "Nombre de tarea", "Duración LB", "Comienzo LB", "Fin LB", "Trabajo LB (h)"], 1):
        put(ws, f"{get_column_letter(i)}6", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    ws.freeze_panes = "D7"
    ws.print_title_rows = "6:6"
    r = 7
    for c in caps:
        ini = min(t.ini for t in c["tareas"])
        fin = max(t.fin for t in c["tareas"])
        h = round(sum(sum(t.jornales.values()) for t in c["tareas"]) * HORAS_DIA, 1)
        for i, v in enumerate([c["id"], c["item"], c["nombre"], dias_txt(fin - ini + 1), fmt_fecha(fecha(ini)),
                               fmt_fecha(fecha(fin)), h], 1):
            put(ws, f"{get_column_letter(i)}{r}", v, F_B, fill=FILL_CL, border=BOX, align=IZQ if i == 3 else CENTRO)
        r += 1
        for t in c["tareas"]:
            for i, v in enumerate([ids[t.uid], t.item, f"   {t.nombre}", dias_txt(t.dur), fmt_fecha(fecha(t.ini)),
                                   fmt_fecha(fecha(t.fin)), round(sum(t.jornales.values()) * HORAS_DIA, 1)], 1):
                put(ws, f"{get_column_letter(i)}{r}", v, F_N, border=BOX, align=IZQ if i == 3 else CENTRO)
            r += 1
    pie(ws, lote, False)

    # ---------------- Ruta crítica
    ws = wb.create_sheet("Ruta crítica")
    titulo(ws, f"RUTA CRÍTICA DEL PROYECTO – LOTE {lote}", lote, centro, 8)
    crit = [t for t in tareas if t.holgura == 0]
    ws.merge_cells("A5:H5")
    put(ws, "A5", f"Método de la ruta crítica (CPM): {len(crit)} partidas con holgura total igual a cero, de "
                  f"{len(tareas)} programadas. Cualquier atraso en ellas atrasa la terminación de la obra.",
        Font(name="Arial", size=9, italic=True), align=IZQ)
    anchos(ws, [5, 9, 52, 9, 15, 15, 16, 9])
    for i, t in enumerate(["Id", "EDT", "Actividad en ruta crítica", "Duración", "Comienzo", "Fin", "Predecesoras",
                           "Holgura total (días)"], 1):
        put(ws, f"{get_column_letter(i)}7", t, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    ws.print_title_rows = "7:7"
    r = 8
    for t in crit:
        pred = ";".join(rel(u, typ, lag) for u, typ, lag in t.pred) or "2"
        for i, v in enumerate([ids[t.uid], t.item, t.nombre, dias_txt(t.dur), fmt_fecha(fecha(t.ini)),
                               fmt_fecha(fecha(t.fin)), pred, 0], 1):
            put(ws, f"{get_column_letter(i)}{r}", v, F_N, border=BOX, align=IZQ if i == 3 else CENTRO)
        r += 1
    pie(ws, lote, False)

    # ---------------- Calendario
    ws = wb.create_sheet("Calendario")
    titulo(ws, f"CALENDARIO DE EJECUCIÓN DEL PROYECTO – LOTE {lote}", lote, centro, 7)
    anchos(ws, [20] * 7)
    ws.merge_cells("A6:G6")
    put(ws, "A6", "Calendario laboral: lunes a sábado, 07:30 – 16:30 (8 horas efectivas, 1 hora de almuerzo). "
                  "Domingos y feriados (Ley 139-97) no laborables.", Font(name="Arial", size=9, italic=True), align=IZQ)
    idx = {fecha(i): i for i in range(fin_proy)}
    activos = {}
    for t in tareas:
        for k in range(t.ini, t.fin + 1):
            activos.setdefault(k, []).append(t)
    r = 8
    mes = dt.date(INICIO.year, INICIO.month, 1)
    MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE",
             "NOVIEMBRE", "DICIEMBRE"]
    while mes <= fin_d:
        ws.merge_cells(f"A{r}:G{r}")
        put(ws, f"A{r}", f"{MESES[mes.month - 1]} {mes.year}", F_HD, fill=FILL_AZ, align=CENTRO)
        r += 1
        for i, n in enumerate(["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"], 1):
            put(ws, f"{get_column_letter(i)}{r}", n, F_B, fill=FILL_CL, border=BOX, align=CENTRO)
        r += 1
        dia = mes
        fila = r
        while dia.month == mes.month:
            col = dia.weekday() + 1
            if dia in idx:
                k = idx[dia]
                caps_dia = sorted({caps[t.cap]["item"] for t in activos.get(k, []) if not t.continua})
                txt = f"{dia.day}  ·  Día {k + 1}\n{len(activos.get(k, []))} partidas\n" + ", ".join(caps_dia[:4])
            elif dia in FERIADOS:
                txt = f"{dia.day}\nFeriado"
            else:
                txt = f"{dia.day}"
            put(ws, f"{get_column_letter(col)}{fila}", txt, Font(name="Arial", size=8), border=BOX,
                align=Alignment(vertical="top", wrap_text=True))
            ws.row_dimensions[fila].height = 48
            if col == 7:
                fila += 1
            dia += dt.timedelta(days=1)
        r = fila + 2
        mes = (mes.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    pie(ws, lote, True)

    os.makedirs(os.path.join(salida, "2_CRONOGRAMA"), exist_ok=True)
    ruta = os.path.join(salida, "2_CRONOGRAMA", f"LOTE {lote} - CRONOGRAMA Y RENDIMIENTOS LANTANAS.xlsx")
    wb.save(ruta)
    if firma:
        firma_hf.insertar(ruta, firma)
    xml = os.path.join(salida, "2_CRONOGRAMA", f"LOTE {lote} - CRONOGRAMA ESQUEMATICO LANTANAS.xml")
    mspdi(xml, d, caps, tareas, ids, id_fin, fin_proy, fecha, oficios, maximo)
    # avance mensual valorizado
    mensual = {}
    for t in tareas:
        for k in range(t.ini, t.fin + 1):
            m = (fecha(k).year, fecha(k).month)
            mensual[m] = mensual.get(m, 0.0) + t.valor / t.dur
    return {"xlsx": ruta, "xml": xml, "dias": fin_proy, "fin": fin_d.isoformat(), "cuadrillas": ncuad,
            "traslape": alfa, "mensual_directo": sorted(mensual.items()), "rendimientos": filas_rend,
            "pico": {CORTO[o]: maximo[o] for o in oficios}}


# ------------------------------------------------------------------ MS Project (MSPDI)
def mspdi(ruta, d, caps, tareas, ids, id_fin, fin_proy, fecha, oficios, maximo):
    def ts(day, h):
        return f"{day:%Y-%m-%d}T{h:02d}:{'30' if h in (7,) else '00'}:00"

    def ini_dt(i):
        return f"{fecha(i):%Y-%m-%d}T08:00:00"

    def fin_dt(i):
        return f"{fecha(i):%Y-%m-%d}T17:00:00"

    def dur(n):
        return f"PT{n * HORAS_DIA}H0M0S"

    x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
         '<Project xmlns="http://schemas.microsoft.com/project">',
         f"<Name>LOTE {d['lote']} - CRONOGRAMA ESQUEMATICO LANTANAS</Name>",
         f"<Title>Cronograma esquemático – {PROCESO} – Lote {d['lote']}</Title>",
         f"<Company>{escape(OFERENTE)}</Company>", "<Author>Ing. Wilton Osiris Díaz Valenzuela</Author>",
         "<ScheduleFromStart>1</ScheduleFromStart>", f"<StartDate>{ini_dt(0)}</StartDate>",
         f"<FinishDate>{fin_dt(fin_proy - 1)}</FinishDate>", "<CalendarUID>1</CalendarUID>",
         "<DefaultStartTime>08:00:00</DefaultStartTime>", "<DefaultFinishTime>17:00:00</DefaultFinishTime>",
         "<MinutesPerDay>480</MinutesPerDay>", "<MinutesPerWeek>2880</MinutesPerWeek>", "<DaysPerMonth>24</DaysPerMonth>",
         "<DurationFormat>7</DurationFormat>", "<WorkFormat>2</WorkFormat>", "<NewTasksEffortDriven>0</NewTasksEffortDriven>",
         "<Calendars><Calendar><UID>1</UID><Name>Estándar LANTANAS (lun-sáb 8 h)</Name><IsBaseCalendar>1</IsBaseCalendar>",
         "<WeekDays>"]
    for dtype in range(1, 8):  # 1 = domingo
        if dtype == 1:
            x.append("<WeekDay><DayType>1</DayType><DayWorking>0</DayWorking></WeekDay>")
        else:
            x.append(f"<WeekDay><DayType>{dtype}</DayType><DayWorking>1</DayWorking><WorkingTimes>"
                     "<WorkingTime><FromTime>08:00:00</FromTime><ToTime>12:00:00</ToTime></WorkingTime>"
                     "<WorkingTime><FromTime>13:00:00</FromTime><ToTime>17:00:00</ToTime></WorkingTime>"
                     "</WorkingTimes></WeekDay>")
    for f in sorted(FERIADOS):
        x.append(f"<WeekDay><DayType>0</DayType><DayWorking>0</DayWorking><TimePeriod><FromDate>{f}T00:00:00</FromDate>"
                 f"<ToDate>{f}T23:59:00</ToDate></TimePeriod></WeekDay>")
    x.append("</WeekDays></Calendar></Calendars><Tasks>")

    def task(uid, nombre, ol, ini, fin, n, summary=0, milestone=0, wbs="", preds=(), crit=0, holg=0):
        s = [f"<Task><UID>{uid}</UID><ID>{uid}</ID><Name>{escape(nombre)}</Name><Type>1</Type>",
             f"<WBS>{escape(wbs)}</WBS><OutlineLevel>{ol}</OutlineLevel>",
             f"<Start>{ini}</Start><Finish>{fin}</Finish><Duration>{dur(n)}</Duration><DurationFormat>7</DurationFormat>",
             f"<Milestone>{milestone}</Milestone><Summary>{summary}</Summary><Critical>{crit}</Critical>",
             f"<TotalSlack>{holg * 4800}</TotalSlack><EffortDriven>0</EffortDriven>",
             "<ConstraintType>0</ConstraintType><CalendarUID>-1</CalendarUID>"]
        for pu, typ, lag in preds:
            t = {"FF": 0, "FS": 1, "SF": 2, "SS": 3}[typ]
            s.append(f"<PredecessorLink><PredecessorUID>{pu}</PredecessorUID><Type>{t}</Type>"
                     f"<LinkLag>{lag * 4800}</LinkLag><LagFormat>7</LagFormat></PredecessorLink>")
        s.append("</Task>")
        return "".join(s)

    x.append(task(0, f"CRONOGRAMA ESQUEMÁTICO – LOTE {d['lote']} – {d['centro']}", 0, ini_dt(0), fin_dt(fin_proy - 1),
                  fin_proy, summary=1))
    x.append(task(1, "HITO: Inicio de los trabajos", 1, ini_dt(0), ini_dt(0), 0, milestone=1, wbs="H-1", crit=1))
    for c in caps:
        ini = min(t.ini for t in c["tareas"])
        fin = max(t.fin for t in c["tareas"])
        x.append(task(c["id"], c["nombre"], 1, ini_dt(ini), fin_dt(fin), fin - ini + 1, summary=1, wbs=c["item"]))
        for t in c["tareas"]:
            preds = [(ids[u], typ, lag) for u, typ, lag in t.pred] or [(1, "FS", 0)]
            x.append(task(ids[t.uid], t.nombre, 2, ini_dt(t.ini), fin_dt(t.fin), t.dur, wbs=t.item, preds=preds,
                          crit=int(t.holgura == 0), holg=t.holgura))
    sin_suc = {t.uid for t in tareas} - {u for t in tareas for u, _, _ in t.pred}
    x.append(task(id_fin, "HITO: Terminación de los trabajos", 1, fin_dt(fin_proy - 1), fin_dt(fin_proy - 1), 0,
                  milestone=1, wbs="H-2", preds=[(ids[u], "FS", 0) for u in sorted(sin_suc)], crit=1))
    x.append("</Tasks><Resources>")
    ruid = {}
    for i, o in enumerate(oficios, start=1):
        ruid[o] = i
        x.append(f"<Resource><UID>{i}</UID><ID>{i}</ID><Name>{escape(CORTO[o])}</Name><Type>1</Type>"
                 f"<Initials>{escape(CORTO[o].split('(')[-1].rstrip(')'))}</Initials><Group>Mano de obra</Group>"
                 f"<MaxUnits>{maximo[o]:.2f}</MaxUnits><CalendarUID>1</CalendarUID>"
                 f"<StandardRate>{d['mano_obra'][o]['jornal'] / HORAS_DIA:.2f}</StandardRate><StandardRateFormat>2</StandardRateFormat>"
                 "</Resource>")
    x.append("</Resources><Assignments>")
    auid = 1
    for t in tareas:
        for o, n in t.personas().items():
            work = round(t.jornales[o] * HORAS_DIA, 2)
            h = int(work)
            m = int(round((work - h) * 60))
            x.append(f"<Assignment><UID>{auid}</UID><TaskUID>{ids[t.uid]}</TaskUID><ResourceUID>{ruid[o]}</ResourceUID>"
                     f"<Units>{n:.2f}</Units><Work>PT{h}H{m}M0S</Work><Start>{ini_dt(t.ini)}</Start>"
                     f"<Finish>{fin_dt(t.fin)}</Finish></Assignment>")
            auid += 1
    x.append("</Assignments></Project>")
    with open(ruta, "w", encoding="utf-8") as fh:
        fh.write("\n".join(x))


if __name__ == "__main__":
    datos = json.load(open(sys.argv[1], encoding="utf-8"))
    res = libro(datos, int(sys.argv[2]), sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else None)
    print(res["xlsx"], res["dias"], res["fin"], res["cuadrillas"], round(res["traslape"], 3), res["pico"])
