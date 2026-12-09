"""Flujograma de caja para la ejecución (Sobre B, no subsanable), por lote, en el
formato de las ofertas anteriores de LANTANAS. Fórmulas vivas enlazadas a la hoja
PARÁMETROS; el avance mensual sale del cronograma del lote.
"""
from __future__ import annotations

import datetime as dt
import os

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import firma_hf
from oferta import BOX, CENTRO, F_HD, FILL_AZ, FILL_CL, IZQ, membrete, pie, put, OBJETO

F_N = Font(name="Arial", size=9)
F_B = Font(name="Arial", size=9, bold=True)
F_SEC = Font(name="Arial", size=10, bold=True, color="0070C0")
F_IN = Font(name="Arial", size=9, color="0000FF")
MONEY = '#,##0.00;[Red]-#,##0.00'
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def libro(d, crono, salida, firma=None):
    lote = d["lote"]
    obra = f"{OBJETO} — LOTE {lote}: {d['centro']}, {d['ubicacion']}"
    total = d["total"]
    directo = d["directo"]
    meses = crono["mensual_directo"]               # [((año, mes), costo directo)]
    n_ej = len(meses)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PARÁMETROS"
    membrete(ws, 4, lote, obra, "FLUJOGRAMA DE CAJA PARA LA EJECUCIÓN – PARÁMETROS")
    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 4
    ws.column_dimensions["D"].width = 70
    ind = {i["nombre"].upper(): i for i in d["indirectos_lista"]}

    def pct(*claves):
        for k, v in ind.items():
            if any(c in k for c in claves) and v["porcentaje"] is not None and "ITBIS" not in k:
                return v["porcentaje"]
        return 0.0

    comp = d["composicion"]
    filas = [
        ("1. CONTRATO", None, None),
        ("Monto de la oferta (total general del listado)", total, "Total general del listado de partidas del lote."),
        ("Costo directo (subtotal de gastos directos)", directo, "Subtotal de gastos directos del listado de partidas."),
        ("Anticipo (MIPYME)", 0.30, "Pliego, condiciones de pago: hasta 30 % para MIPYME, contra garantía de buen uso del anticipo."),
        ("2. DEDUCCIONES SOBRE CADA CUBICACIÓN", None, None),
        ("Amortización del anticipo (proporcional)", "=B9", "Se amortiza en cada cubicación en la misma proporción del anticipo."),
        ("Retención supervisión", pct("SUPERVI"), "Incluida en los gastos indirectos del listado."),
        ("Ley 6-86 (FOPETCONS)", pct("6-86"), "Fondo de Pensiones de los Trabajadores de la Construcción."),
        ("CODIA (Decreto 319-98)", pct("CODIA"), "Tasa profesional 1 x 1000."),
        ("Retención ISR (Circular 08 DGII)", 0.05, "Pago a cuenta del ISR; crédito fiscal en la declaración anual."),
        ("ITBIS Norma 07-2007 – base sobre el valor cubicado", 0.10, "ITBIS de servicios de construcción sobre el 10 % del valor."),
        ("ITBIS – tasa", 0.18, "Tasa general."),
        ("3. ESTRUCTURA DE COSTOS (según el análisis de costos de la oferta)", None, None),
        ("Materiales (incl. ITBIS) – % del costo directo", comp["materiales"], "Suma de materiales de todos los análisis."),
        ("Mano de obra con cargas sociales y herramientas – % del costo directo", comp["mano_obra"], "Suma de la mano de obra de todos los análisis."),
        ("Equipos y maquinaria – % del costo directo", "=1-B19-B20", "Suma de equipos de todos los análisis."),
        ("Materiales pagados al contado (mismo mes)", 0.60, "El resto con crédito de suplidores a 30 días."),
        ("Gastos administrativos (% del costo directo)", pct("ADMINIS"), "Gastos indirectos del listado."),
        ("Transporte (% del costo directo)", pct("TRANSPORTE"), "Gastos indirectos del listado."),
        ("Seguros y fianzas (% del costo directo)", pct("SEGURO"), "Pólizas de fiel cumplimiento, buen uso del anticipo, todo riesgo y responsabilidad civil al inicio."),
        ("Imprevistos (% del costo directo)", pct("IMPREVIS"), "Se suponen consumidos en su totalidad."),
        ("Dirección técnica – parte que es costo de personal profesional", 0.40, "Director de obra, residente y personal técnico durante la ejecución."),
        ("Dirección técnica (% del costo directo)", pct("DIRECC", "RESPONSABILIDAD"), "Gastos indirectos del listado."),
        ("Otros indirectos de monto fijo (estudio de suelos, control de calidad)",
         round(sum(v["monto"] or 0 for v in d["indirectos_lista"] if v["porcentaje"] is None), 2), "Montos fijos del listado; se pagan en los dos primeros meses."),
        ("4. CALENDARIO", None, None),
        ("Mes 0 (firma del contrato y garantías)", dt.datetime(2027, 1, 1), "Firma del contrato prevista para el 19/01/2027 según el cronograma del proceso."),
        ("Desfase cubicación → cobro (meses)", 2, "Pago ≤ 30 días hábiles desde la certificación; cubicación al cierre del mes."),
    ]
    r = 9
    ref = {}
    for txt, val, nota in filas:
        if val is None:
            put(ws, f"A{r}", txt, F_HD, fill=FILL_AZ, border=BOX)
            put(ws, f"B{r}", "Valor", F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
            put(ws, f"D{r}", "Criterio", F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
        else:
            put(ws, f"A{r}", txt, F_N, border=BOX, align=IZQ)
            fmt = "0.00%" if isinstance(val, float) and val < 1.5 else ("mmm-yyyy" if isinstance(val, dt.datetime) else "#,##0.00")
            if isinstance(val, int) and val < 50:
                fmt = "0"
            if isinstance(val, str):
                fmt = "0.00%"
            put(ws, f"B{r}", val, F_IN, fmt=fmt, border=BOX)
            put(ws, f"D{r}", nota, F_N, border=BOX, align=IZQ)
            ref[txt[:12]] = r
        r += 1
    # filas fijas: B7 total? se usa el número de fila según el orden de arriba
    R = {k: v for k, v in zip(["_", "total", "directo", "anticipo", "_", "amort", "sup", "ley", "codia", "isr", "itbb", "itbt",
                               "_", "mat", "mo", "eq", "contado", "adm", "transp", "seg", "impr", "dtcosto", "dt", "fijos",
                               "_", "mes0", "desfase"], range(9, 9 + len(filas))) if k != "_"}
    assert len(R) == sum(1 for f in filas if f[1] is not None)
    # corrige las referencias internas escritas a mano
    ws[f"B{R['amort']}"] = f"=B{R['anticipo']}"
    ws[f"B{R['eq']}"] = f"=1-B{R['mat']}-B{R['mo']}"
    ws[f"B{R['amort']}"].number_format = ws[f"B{R['eq']}"].number_format = "0.00%"
    # curva de avance
    r += 1
    put(ws, f"A{r}", "5. CURVA DE AVANCE FÍSICO-FINANCIERO (% del costo directo ejecutado por mes, según el cronograma)",
        F_HD, fill=FILL_AZ, border=BOX)
    put(ws, f"B{r}", "Valor", F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    r += 1
    curva0 = r
    acum = 0.0
    for i, ((y, m), v) in enumerate(meses, start=1):
        p = round(v / directo, 4) if i < n_ej else round(1 - acum, 4)
        acum += p
        put(ws, f"A{r}", f"Mes {i} ({MESES[m - 1]}-{y})", F_N, border=BOX)
        put(ws, f"B{r}", p, F_IN, fmt="0.00%", border=BOX)
        r += 1
    put(ws, f"A{r}", "Total (debe ser 100 %)", F_B, border=BOX)
    put(ws, f"B{r}", f"=SUM(B{curva0}:B{r - 1})", F_B, fmt="0.00%", border=BOX)
    pie(ws, lote, False)

    P = lambda k: f"PARÁMETROS!$B${R[k]}"
    # ------------------------------------------------------------- flujo
    fs = wb.create_sheet("FLUJO DE CAJA")
    n_cols = n_ej + 4                 # mes 0 + ejecución + cobros pendientes
    last = 2 + n_cols + 1
    membrete(fs, last, lote, obra, "FLUJOGRAMA DE CAJA PARA LA EJECUCIÓN (RD$)")
    fs.column_dimensions["A"].width = 6
    fs.column_dimensions["B"].width = 50
    for k in range(n_cols + 1):
        fs.column_dimensions[get_column_letter(3 + k)].width = 14.5
    col = lambda k: get_column_letter(3 + k)       # k = mes 0..n_cols-1 ; n_cols = TOTAL
    TOT = col(n_cols)
    h = 9
    put(fs, f"B{h}", "Mes del contrato", F_HD, fill=FILL_AZ, border=BOX)
    put(fs, f"B{h + 1}", "Período", F_HD, fill=FILL_AZ, border=BOX)
    for k in range(n_cols):
        put(fs, f"{col(k)}{h}", k, F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
        put(fs, f"{col(k)}{h + 1}", f"=EDATE({P('mes0')},{k})", F_HD, fmt="mmm-yyyy", fill=FILL_AZ, border=BOX, align=CENTRO)
    put(fs, f"{TOT}{h}", "TOTAL", F_HD, fill=FILL_AZ, border=BOX, align=CENTRO)
    put(fs, f"{TOT}{h + 1}", "", F_HD, fill=FILL_AZ, border=BOX)
    fs.print_title_rows = f"{h}:{h + 1}"
    fs.freeze_panes = f"C{h + 2}"
    r = h + 2
    filas_f = {}

    def seccion(t):
        nonlocal r
        fs.merge_cells(f"A{r}:{TOT}{r}")
        put(fs, f"A{r}", t, F_SEC, fill=FILL_CL)
        r += 1

    def fila(cod, nombre, fk, bold=False, total=True):
        nonlocal r
        put(fs, f"A{r}", cod, F_B if bold else F_N, border=BOX, align=CENTRO)
        put(fs, f"B{r}", nombre, F_B if bold else F_N, border=BOX, align=IZQ)
        for k in range(n_cols):
            v = fk(k, r)
            put(fs, f"{col(k)}{r}", 0 if v == "0" else v, F_B if bold else F_N, fmt=MONEY, border=BOX)
        if total:
            put(fs, f"{TOT}{r}", f"=SUM({col(0)}{r}:{col(n_cols - 1)}{r})", F_B, fmt=MONEY, border=BOX)
        else:
            put(fs, f"{TOT}{r}", "", F_N, border=BOX)
        filas_f[cod or nombre] = r
        r += 1
        return r - 1

    def avance(k):
        return f"PARÁMETROS!$B${curva0 + k - 1}" if 1 <= k <= n_ej else "0"

    seccion("A. PROGRAMA DE EJECUCIÓN Y CUBICACIONES")
    ra1 = fila("A.1", "Avance físico-financiero del mes (% del costo directo)", lambda k, r: f"={avance(k)}")
    for k in range(n_cols):
        fs[f"{col(k)}{ra1}"].number_format = "0.00%"
    fs[f"{TOT}{ra1}"].number_format = "0.00%"
    ra2 = fila("A.2", "Obra ejecutada en el mes (a precios de la oferta)", lambda k, r: f"={col(k)}{ra1}*{P('total')}")
    ra3 = fila("A.3", "Obra ejecutada acumulada", lambda k, r: f"={col(k)}{ra2}" if k == 0 else f"={col(k - 1)}{r}+{col(k)}{ra2}",
               total=False)
    ra5 = fila("A.4", "Cubicación presentada (al cierre del mes)", lambda k, r: f"={col(k)}{ra2}")
    r += 1
    seccion("B. INGRESOS (ENTRADAS DE CAJA)")
    rb1 = fila("B.1", "Anticipo 30 % (contra garantía de buen uso del anticipo)",
               lambda k, r: f"={P('total')}*{P('anticipo')}" if k == 1 else "0")
    rb2 = fila("B.2", "Cubicación bruta cobrada en el mes",
               lambda k, r: f"=IF({k}-{P('desfase')}>=0,INDEX(${col(0)}${ra5}:${col(n_cols - 1)}${ra5},1,{k}-{P('desfase')}+1),0)")
    ded = [("(-) Amortización del anticipo", "amort"), ("(-) Retención supervisión", "sup"), ("(-) Ley 6-86", "ley"),
           ("(-) CODIA (0.1 %)", "codia"), ("(-) Retención ISR 5 % (crédito fiscal)", "isr")]
    for nom, k_ in ded:
        fila("", nom, lambda k, r, k_=k_: f"=-{col(k)}{rb2}*{P(k_)}")
    fila("", "(-) ITBIS Norma 07-2007 (18 % sobre el 10 %)", lambda k, r: f"=-{col(k)}{rb2}*{P('itbb')}*{P('itbt')}")
    rb3 = fila("B.3", "Cobro neto de cubicaciones", lambda k, r: f"=SUM({col(k)}{rb2}:{col(k)}{r - 1})", bold=True)
    rb = fila("B", "TOTAL INGRESOS", lambda k, r: f"={col(k)}{rb1}+{col(k)}{rb3}", bold=True)
    r += 1
    seccion("C. EGRESOS (SALIDAS DE CAJA)")
    cd = lambda k: f"{col(k)}{ra1}*{P('directo')}"
    re_ = [
        fila("C.1", "Materiales – pago de contado", lambda k, r: f"={cd(k)}*{P('mat')}*{P('contado')}"),
        fila("C.2", "Materiales – crédito de suplidores a 30 días",
             lambda k, r: "0" if k == 0 else f"={cd(k - 1)}*{P('mat')}*(1-{P('contado')})"),
        fila("C.3", "Mano de obra (nómina con cargas sociales)", lambda k, r: f"={cd(k)}*{P('mo')}"),
        fila("C.4", "Equipos y maquinaria", lambda k, r: f"={cd(k)}*{P('eq')}"),
        fila("C.5", "Dirección técnica (personal profesional)",
             lambda k, r: f"={P('directo')}*{P('dt')}*{P('dtcosto')}/{n_ej}" if 1 <= k <= n_ej else "0"),
        fila("C.6", "Gastos administrativos",
             lambda k, r: f"={P('directo')}*{P('adm')}/{n_ej}" if 1 <= k <= n_ej else "0"),
        fila("C.7", "Transporte", lambda k, r: f"={cd(k)}*{P('transp')}"),
        fila("C.8", "Imprevistos", lambda k, r: f"={cd(k)}*{P('impr')}"),
        fila("C.9", "Seguros y fianzas (pólizas al inicio)", lambda k, r: f"={P('directo')}*{P('seg')}" if k == 0 else "0"),
        fila("C.10", "Estudios, ensayos y control de calidad",
             lambda k, r: f"={P('fijos')}/2" if k in (1, 2) else "0"),
    ]
    rc = fila("C", "TOTAL EGRESOS", lambda k, r: f"=SUM({col(k)}{re_[0]}:{col(k)}{re_[-1]})", bold=True)
    r += 1
    seccion("D. RESULTADO DE CAJA")
    rd1 = fila("D.1", "FLUJO NETO DEL MES (B - C)", lambda k, r: f"={col(k)}{rb}-{col(k)}{rc}", bold=True)
    rd2 = fila("D.2", "FLUJO ACUMULADO", lambda k, r: f"={col(k)}{rd1}" if k == 0 else f"={col(k - 1)}{r}+{col(k)}{rd1}",
               bold=True, total=False)
    fila("D.3", "Necesidad de financiamiento (saldo acumulado negativo)", lambda k, r: f"=MAX(0,-{col(k)}{rd2})", total=False)
    r += 1
    seccion("E. INDICADORES")
    rng = f"{col(0)}{rd2}:{col(n_cols - 1)}{rd2}"
    ind_f = [("Necesidad máxima de financiamiento (cubierta con fondos propios y línea de crédito bancaria)",
              f"=MAX(0,-MIN({rng}))", MONEY),
             ("Meses con saldo acumulado negativo", f'=COUNTIF({rng},"<0")', "0"),
             ("Anticipo amortizado al final", f'=IF(ROUND(-SUM({col(0)}{rb2 + 1}:{col(n_cols - 1)}{rb2 + 1})-{P("total")}*{P("anticipo")},0)=0,"100 % amortizado","Revisar")', None),
             ("Saldo de caja al cierre del contrato", f"={col(n_cols - 1)}{rd2}", MONEY),
             ("Saldo de caja incluyendo el crédito fiscal del ISR retenido (compensable en la declaración IR-2)",
              f"={col(n_cols - 1)}{rd2}-{TOT}{rb2 + 5}", MONEY)]
    for txt, frm, fmt in ind_f:
        fs.merge_cells(f"B{r}:{col(2)}{r}")
        put(fs, f"B{r}", txt, F_N, border=BOX, align=IZQ)
        put(fs, f"{col(3)}{r}", frm, F_B, fmt=fmt, border=BOX)
        r += 1
    pie(fs, lote, True)
    wb._sheets = [fs, ws]
    wb.active = 0
    os.makedirs(os.path.join(salida, "1_OFERTA ECONOMICA"), exist_ok=True)
    ruta = os.path.join(salida, "1_OFERTA ECONOMICA", f"LOTE {lote} - FLUJOGRAMA DE CAJA LANTANAS.xlsx")
    wb.save(ruta)
    if firma:
        firma_hf.insertar(ruta, firma)
    return ruta
