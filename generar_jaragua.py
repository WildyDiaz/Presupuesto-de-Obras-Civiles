"""
Genera el presupuesto de Aceras de Hormigón – Hotel Jaragua
Lantana Business Corp SRL.  |  Ing. Wilton Díaz – CODIA 20798

Replica el formato original con los 5 hojas:
  1. PRESUPUESTO
  2. VOLUMETRIA
  3. ANALISIS DE COSTOS
  4. CRONOGRAMA
  5. ESPECIFICACIONES
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
import datetime

# ── Paleta exacta del original ─────────────────────────────────────────────────
NAVY    = "1F3864"   # encabezado principal
BLUE    = "2E75B6"   # sub-encabezado
LBLUE   = "4472C4"   # encabezado de sección
SKYBLUE = "BDD7EE"   # fila de capítulo
VLBLUE  = "DEEAF1"   # fila info / indirectos alternos
LGRAY   = "F2F2F2"   # fila dato par
WHITE   = "FFFFFF"   # fila dato impar
YELLOW  = "FFFF00"   # celda editable VOLUMETRIA
ORANGE  = "FCE4D6"   # imprevistos
DGRAY   = "D6DCE4"   # sub-sección materiales/MO

FC_W  = "FFFFFF"   # texto blanco
FC_B  = "000000"   # texto negro
FC_BL = "0070C0"   # texto azul (valores editables)
FC_G  = "375623"   # texto verde (fórmulas cruzadas)
FC_OR = "FCE4D6"   # texto salmón (nota en fila total VOL.)

def pf(hex6):
    return PatternFill("solid", fgColor=hex6)

def ft(bold=False, sz=10, color=FC_B, italic=False):
    return Font(bold=bold, size=sz, color=color, italic=italic, name="Calibri")

def bd():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def al(h="general", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def rh(ws, row, height):
    ws.row_dimensions[row].height = height

def cw(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w

def mc(ws, rng):
    ws.merge_cells(rng)

def c(ws, row, col,
      val=None,
      bg=WHITE, fc=FC_B, bold=False, sz=10, italic=False,
      halign="general", valign="center", wrap=False,
      numfmt=None, border=True):
    cell = ws.cell(row=row, column=col, value=val)
    cell.fill   = pf(bg)
    cell.font   = ft(bold=bold, sz=sz, color=fc, italic=italic)
    cell.alignment = al(h=halign, v=valign, wrap=wrap)
    if numfmt:
        cell.number_format = numfmt
    if border:
        cell.border = bd()
    return cell

def fill_row(ws, row, cols, bg, fc=FC_B, bold=False, sz=10):
    """Rellena todo el ancho de una fila con un color (sin valor)."""
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = pf(bg)
        cell.font = ft(bold=bold, sz=sz, color=fc)

# ══════════════════════════════════════════════════════════════════════════════
#  HOJA 1 – PRESUPUESTO
# ══════════════════════════════════════════════════════════════════════════════

def sheet_presupuesto(wb):
    ws = wb.create_sheet("PRESUPUESTO")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A12"

    cw(ws, {"A": 9, "B": 58, "C": 11, "D": 8, "E": 17, "F": 21})

    # ── Encabezado empresa (filas 1-4) ─────────────────────────────────────
    for r, (txt, bg, sz) in enumerate([
        ("Lantana Business Corp SRL.",                         NAVY,  13),
        ("MOVIMIENTOS DE TIERRAS Y EDIFICACIONES",              NAVY,  11),
        ("Tel: (809) 779-7051  |  lantanabusinesscorp@gmail.com  |  RNC: 131-20942-4", BLUE, 10),
        ("PRESUPUESTO – ACERAS DE HORMIGÓN CON MALLA ELECTROSOLDADA", LBLUE, 12),
    ], start=1):
        mc(ws, f"A{r}:F{r}")
        cell = ws.cell(row=r, column=1, value=txt)
        cell.fill = pf(bg); cell.font = ft(bold=True, sz=sz, color=FC_W)
        cell.alignment = al(h="center")
        cell.border = bd()
        rh(ws, r, 19.5 if r < 4 else 25.5)

    # Fila 5: espaciador
    fill_row(ws, 5, 6, WHITE); rh(ws, 5, 6)

    # ── Información del proyecto (filas 6-10) ──────────────────────────────
    info = [
        (6,  "Lugar:",    "Santo Domingo, Rep. Dom.", "Fecha:",   "Junio 2026"),
        (7,  "Proyecto:", "George Washington - Hotel Jaragua", None, None),
        (8,  "Atención:", "Lic. Wascar Soto  |  Transamerican Hoteles S.A.S.  |  RNC: 010-13284-1", None, None),
        (9,  "Asunto:",   "Construcción Aceras Perimetral en Parqueo  |  Ancho: 1.20m  |  e=10cm  |  f'c=210 Kg/cm²", None, None),
        (10, "Área Aprox.:", "293.10 M²  (sujeto a cubicación final de ambas partes)", None, None),
    ]
    for row, lbl, val, lbl2, val2 in info:
        c(ws, row, 1, lbl,  bg=VLBLUE, fc=FC_B, bold=True, sz=10, halign="right")
        if row == 6:
            c(ws, row, 2, val,  bg=WHITE, fc=FC_B, sz=10)
            c(ws, row, 3, None, bg=WHITE)
            c(ws, row, 4, lbl2, bg=VLBLUE, fc=FC_B, bold=True, sz=10, halign="right")
            c(ws, row, 5, val2, bg=WHITE, fc=FC_B, sz=10)
            c(ws, row, 6, None, bg=WHITE)
        else:
            mc(ws, f"B{row}:F{row}")
            c(ws, row, 2, val, bg=WHITE, fc=FC_B, sz=10)
            for col in [3, 4, 5, 6]:
                ws.cell(row=row, column=col).fill = pf(WHITE)
        rh(ws, row, 16.5)

    # Fila 11: espaciador
    fill_row(ws, 11, 6, WHITE); rh(ws, 11, 6)

    # ── Encabezados tabla (fila 12) ────────────────────────────────────────
    for col, txt in enumerate(["ITEM","PARTIDAS","CANT.","UD.","P.U. (RD$)","VALOR TOTAL (RD$)"], 1):
        c(ws, 12, col, txt, bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center", valign="center", wrap=True)
    rh(ws, 12, 27.8)

    # ── Capítulos y partidas ───────────────────────────────────────────────
    # Formato: (row, tipo, item, descripcion, cant, ud, pu, total_formula)
    # tipo: 'cap' = capítulo (SKYBLUE), 'item' = partida (LGRAY/WHITE alternando)
    items = [
        # Cap 1
        (13, 'cap',  "1",    "PARTIDAS GENERALES",
              None, None, "Sub Total", "=F14"),
        (14, 'item', "1.01", "Control Topográfico – Replanteo y Charrancha de Aceras Perimetrales",
              1, "PA", 25000, "=C14*E14"),
        # Cap 2
        (15, 'cap',  "2",    "MOVIMIENTO DE TIERRAS",
              None, None, "Sub Total", "=SUM(F16:F18)"),
        (16, 'item', "2.01", "Excavaciones Diversas – Corte manual en zonas con desnivel (incl. Bajos de Badens)",
              "=VOLUMETRIA!F41", "M³N", 825, "=C16*E16"),
        (17, 'item', "2.02", "Suministro, Regado, Nivelado y Compactado – Relleno Reposición Granzote Granulado Bajo Aceras e=10 cm Promedio",
              "=VOLUMETRIA!F33", "M³C", 1137.83, "=C17*E17"),
        (18, 'item', "2.03", "Bote Material Sobrante Producto Excavación (Camión Volteo 8 M³)",
              "=VOLUMETRIA!F45", "Uds", 5500, "=C18*E18"),
        # Cap 3
        (19, 'cap',  "3",    "HORMIGÓN ARMADO  (f'c = 210 Kg/cm²  |  Fy = 4,200 Kg/cm²)",
              None, None, "Sub Total", "=SUM(F20:F21)"),
        (20, 'item', "3.01", "Acera Hormigón e=0.10m – Malla Electrosoldada D2.3 15×15 – Frotado – Hormigón 210 Kg/cm²",
              "=VOLUMETRIA!F29", "M²", 1798.16, "=C20*E20"),
        (21, 'item', "3.02", "Baden de 2.00m Ancho y Espesor 0.25m – Malla Electrosoldada 15×15 – Frotado y Centro Liso",
              "=VOLUMETRIA!F52", "M³", 16352.78, "=C21*E21"),
        # Cap 4
        (22, 'cap',  "4",    "MISCELÁNEOS",
              None, None, "Sub Total", "=F23"),
        (23, 'item', "4.01", "Limpieza Continua y Final de Obra (Incluye Bote de Residuos)",
              1, "PA", 15000, "=C23*E23"),
    ]

    item_bg_toggle = True
    for row, tipo, item, desc, cant, ud, pu, total in items:
        rh(ws, row, 18.0 if tipo == 'cap' else 19.5)
        if tipo == 'cap':
            c(ws, row, 1, item, bg=SKYBLUE, fc=FC_B, bold=True, sz=10, halign="center")
            c(ws, row, 2, desc, bg=SKYBLUE, fc=FC_B, bold=True, sz=10)
            c(ws, row, 3, None, bg=SKYBLUE, fc=FC_B, bold=True)
            c(ws, row, 4, None, bg=SKYBLUE, fc=FC_B, bold=True)
            c(ws, row, 5, pu,   bg=SKYBLUE, fc=FC_B, bold=True, sz=10, halign="right")  # "Sub Total"
            c(ws, row, 6, total, bg=SKYBLUE, fc=FC_B, bold=True, sz=10, halign="right",
              numfmt='#,##0.00')
            item_bg_toggle = True
        else:
            bg = LGRAY if item_bg_toggle else WHITE
            item_bg_toggle = not item_bg_toggle
            c(ws, row, 1, item, bg=bg, fc=FC_B, sz=10, halign="center")
            c(ws, row, 2, desc, bg=bg, fc=FC_B, sz=9)
            # Columna C: si es fórmula VOLUMETRIA → verde, si manual → azul
            cant_fc = FC_G if isinstance(cant, str) and "VOLUMETRIA" in cant else FC_BL
            c(ws, row, 3, cant, bg=bg, fc=cant_fc, sz=10, halign="center")
            c(ws, row, 4, ud,   bg=bg, fc=FC_B, sz=10, halign="center")
            c(ws, row, 5, pu,   bg=bg, fc=FC_BL, sz=10, halign="right", numfmt='#,##0.00')
            c(ws, row, 6, total, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')

    # Fila 24: espaciador
    fill_row(ws, 24, 6, WHITE); rh(ws, 24, 7.5)

    # ── SUB-TOTAL GASTOS DIRECTOS (fila 25) ───────────────────────────────
    mc(ws, "A25:E25")
    c(ws, 25, 1, "SUB-TOTAL GASTOS DIRECTOS", bg=NAVY, fc=FC_W, bold=True, sz=11, halign="right")
    for col in [2, 3, 4, 5]:
        ws.cell(row=25, column=col).fill = pf(NAVY)
    c(ws, 25, 6, "=SUM(F13,F15,F19,F22)", bg=NAVY, fc=FC_W, bold=True, sz=11,
      halign="right", numfmt='#,##0.00')
    rh(ws, 25, 21.8)

    # ── GASTOS INDIRECTOS header (fila 26) ────────────────────────────────
    mc(ws, "A26:F26")
    c(ws, 26, 1, "GASTOS INDIRECTOS", bg=BLUE, fc=FC_W, bold=True, sz=11, halign="center")
    for col in [2, 3, 4, 5, 6]:
        ws.cell(row=26, column=col).fill = pf(BLUE)
    rh(ws, 26, 18)

    # ── Filas de gastos indirectos (27-34) ────────────────────────────────
    indirectos = [
        (27, 0.10,  "Dirección Técnica (Supervisión y Administración de Obra)", "=F25*A27", VLBLUE),
        (28, 0.02,  "Transporte de Equipos y Materiales",                        "=F25*A28", WHITE),
        (29, 0.02,  "Gastos Administrativos",                                    "=F25*A29", VLBLUE),
        (30, 0.035, "Seguro Social – Póliza de Accidente Laboral",               "=F25*A30", WHITE),
        (31, 0.001, "CODIA – Aportación Colegio Dominicano de Ingenieros y Arquitectos", "=F25*A31", VLBLUE),
        (32, 0.01,  "Ley 6-86 – Pensión y Jubilación",                          "=F25*A32", WHITE),
        (33, 0.01,  "Prestaciones Laborales",                                    "=F25*A33", VLBLUE),
        (34, 0.18,  "ITBIS (18%) – Aplicado sobre Dirección Técnica (Servicio Profesional gravado)", "=F27*0.18", VLBLUE),
    ]
    for row, pct, desc, formula, bg in indirectos:
        c(ws, row, 1, pct,  bg=bg, fc=FC_B, sz=10, halign="center", numfmt='0.0%')
        mc(ws, f"B{row}:E{row}")
        c(ws, row, 2, desc, bg=bg, fc=FC_B, sz=10)
        for col in [3, 4, 5]:
            ws.cell(row=row, column=col).fill = pf(bg)
        c(ws, row, 6, formula, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
        rh(ws, row, 16.5)

    # ── SUB-TOTAL INDIRECTOS (fila 35) ────────────────────────────────────
    mc(ws, "A35:E35")
    c(ws, 35, 1, "SUB-TOTAL GASTOS INDIRECTOS", bg=BLUE, fc=FC_W, bold=True, sz=10, halign="right")
    for col in [2, 3, 4, 5]:
        ws.cell(row=35, column=col).fill = pf(BLUE)
    c(ws, 35, 6, "=SUM(F27:F34)", bg=BLUE, fc=FC_W, bold=True, sz=10, halign="right", numfmt='#,##0.00')
    rh(ws, 35, 19.5)

    # Fila 36: espaciador
    fill_row(ws, 36, 6, WHITE); rh(ws, 36, 7.5)

    # ── Imprevistos (fila 37) ─────────────────────────────────────────────
    c(ws, 37, 1, 0.05, bg=ORANGE, fc=FC_B, sz=10, halign="center", numfmt='0%')
    mc(ws, "B37:E37")
    c(ws, 37, 2, "Imprevistos – Solo si se ejecutan Partidas Adicionales Justificadas",
      bg=ORANGE, fc=FC_B, sz=10)
    for col in [3, 4, 5]:
        ws.cell(row=37, column=col).fill = pf(ORANGE)
    c(ws, 37, 6, "=F25*0.05", bg=ORANGE, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    rh(ws, 37, 16.5)

    # Fila 38: espaciador
    fill_row(ws, 38, 6, WHITE); rh(ws, 38, 6)

    # ── Totales finales (filas 39-41) ─────────────────────────────────────
    mc(ws, "A39:D39"); mc(ws, "E39:F39")
    c(ws, 39, 1, "VALOR A CONTRATAR  (RD$)", bg=NAVY, fc=FC_W, bold=True, sz=11, halign="right")
    for col in [2, 3, 4]:
        ws.cell(row=39, column=col).fill = pf(NAVY)
    c(ws, 39, 5, "=F25+F35+F37", bg=NAVY, fc=FC_W, bold=True, sz=11, halign="right", numfmt='#,##0.00')
    ws.cell(row=39, column=6).fill = pf(NAVY)
    rh(ws, 39, 24)

    mc(ws, "A40:D40")
    c(ws, 40, 1, "Tipo de Cambio  (RD$/USD)", bg=VLBLUE, fc=FC_B, bold=False, sz=10, halign="right")
    for col in [2, 3, 4]:
        ws.cell(row=40, column=col).fill = pf(VLBLUE)
    c(ws, 40, 5, 60, bg=VLBLUE, fc=FC_BL, bold=True, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, 40, 6, None, bg=VLBLUE)
    rh(ws, 40, 24)

    mc(ws, "A41:D41"); mc(ws, "E41:F41")
    c(ws, 41, 1, "VALOR A CONTRATAR  (USD)", bg=NAVY, fc=FC_W, bold=True, sz=11, halign="right")
    for col in [2, 3, 4]:
        ws.cell(row=41, column=col).fill = pf(NAVY)
    c(ws, 41, 5, "=E39/E40", bg=NAVY, fc=FC_W, bold=True, sz=11, halign="right", numfmt='#,##0.00')
    ws.cell(row=41, column=6).fill = pf(NAVY)
    rh(ws, 41, 24)

    # Fila 42: espaciador
    fill_row(ws, 42, 6, WHITE); rh(ws, 42, 9.8)

    # ── NOTAS Y CONDICIONES (fila 43 en adelante) ─────────────────────────
    mc(ws, "A43:F43")
    c(ws, 43, 1, "NOTAS Y CONDICIONES", bg=NAVY, fc=FC_W, bold=True, sz=11, halign="center")
    for col in [2, 3, 4, 5, 6]:
        ws.cell(row=43, column=col).fill = pf(NAVY)
    rh(ws, 43, 18)

    notas = [
        "– Los volúmenes están sujetos a cubicación final de ambas partes. Avances a negociar.",
        "– Las especificaciones de las partidas están descritas en cada una y en la hoja ESPECIFICACIONES.",
        "– Las partidas ejecutadas no consideradas en este presupuesto serán tratadas como adicionales o imprevistos.",
        "– El monto de Imprevistos solo se utiliza si se ejecutan partidas adicionales debidamente justificadas.",
        "– Este presupuesto es válido por los próximos tres (3) meses luego de su entrega. Pasada esa fecha, los precios unitarios deben ser revisados y ajustados al valor de mercado vigente.",
        "– Normativa aplicable: ACI 318-19, ASCE 7-22, MOPC RD. Hormigón: f'c=210 Kg/cm². Malla: D2.3 15×15.",
        "– * Los precios unitarios incluyen materiales, mano de obra, equipos y rendimientos propios del contratista.",
        "– * Ver hojas VOLUMETRIA y ANALISIS DE COSTOS para detalle de cálculos y justificación de precios.",
    ]
    nota_bgs = [VLBLUE, WHITE, LGRAY, WHITE, VLBLUE, WHITE, LGRAY, WHITE]
    for i, (nota, bg) in enumerate(zip(notas, nota_bgs), start=44):
        mc(ws, f"A{i}:F{i}")
        c(ws, i, 1, nota, bg=bg, fc=FC_B, sz=9, halign="left", valign="center", wrap=True)
        for col in [2, 3, 4, 5, 6]:
            ws.cell(row=i, column=col).fill = pf(bg)
        rh(ws, i, 15.8)

    # Fila 52: espaciador
    fill_row(ws, 52, 6, WHITE); rh(ws, 52, 9.8)

    # ── Firma (fila 53) ───────────────────────────────────────────────────
    mc(ws, "A53:C53")
    c(ws, 53, 1, None, bg=WHITE)
    for col in [2, 3]:
        ws.cell(row=53, column=col).fill = pf(WHITE)
    mc(ws, "D53:F53")
    c(ws, 53, 4, "Recibido Por:  Ing. Wilton Díaz  —  CODIA 20798",
      bg=WHITE, fc=FC_B, bold=True, sz=10, halign="center")
    for col in [5, 6]:
        ws.cell(row=53, column=col).fill = pf(WHITE)
    rh(ws, 53, 18)


# ══════════════════════════════════════════════════════════════════════════════
#  HOJA 2 – VOLUMETRIA
# ══════════════════════════════════════════════════════════════════════════════

def sheet_volumetria(wb):
    ws = wb.create_sheet("VOLUMETRIA")
    ws.sheet_view.showGridLines = False

    cw(ws, {"A": 6, "B": 44, "C": 12, "D": 8, "E": 8, "F": 14, "G": 8, "H": 38})

    # ── Encabezados (filas 1-2) ───────────────────────────────────────────
    mc(ws, "A1:H1")
    c(ws, 1, 1, "VOLUMETRÍA DETALLADA – ACERAS PERIMETRAL PARQUEO | HOTEL JARAGUA",
      bg=NAVY, fc=FC_W, bold=True, sz=13, halign="center"); rh(ws, 1, 25.5)
    for col in range(2, 9): ws.cell(row=1, column=col).fill = pf(NAVY)

    mc(ws, "A2:H2")
    c(ws, 2, 1, "Modifique las celdas amarillas de Datos Generales y todo se actualiza automáticamente.",
      bg=BLUE, fc=FC_W, sz=10, halign="center"); rh(ws, 2, 18)
    for col in range(2, 9): ws.cell(row=2, column=col).fill = pf(BLUE)

    # Fila 3: espaciador
    fill_row(ws, 3, 8, WHITE); rh(ws, 3, 7.5)

    # ── DATOS GENERALES (filas 4-11) ─────────────────────────────────────
    mc(ws, "A4:H4")
    c(ws, 4, 1, "DATOS GENERALES  (Celdas de entrada editables – fondo amarillo)",
      bg=LBLUE, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 4, 19.5)
    for col in range(2, 9): ws.cell(row=4, column=col).fill = pf(LBLUE)

    # Encabezados de la tabla de datos generales (fila 5)
    for col, txt in enumerate(["Código","Parámetro","VALOR","Unidad","","","","Descripción"], 1):
        c(ws, 5, col, txt if txt else None, bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 5, 18)

    datos_gen = [
        (6,  "AARCO", "Ancho estándar acera",       1.2,  "m",   "Ancho predominante de acera perimetral en parqueo"),
        (7,  "AALT",  "Ancho alternativo (acceso)",  1.4,  "m",   "Sección más ancha en accesos peatonales"),
        (8,  "ADUB",  "Ancho entrada vehicular",     2.4,  "m",   "Ancho doble en entradas de vehículos"),
        (9,  "ESPA",  "Espesor acera",               0.1,  "m",   "ACI 318-19: e ≥ 8 cm – adopt. 10 cm"),
        (10, "ESPB",  "Espesor badén",               0.25, "m",   "Mayor resistencia carga vehicular – e ≥ 20cm adopt. 25cm"),
        (11, "NBOT",  "No. camiones bote (viajes)",  2,    "Uds", "Camiones volteo 8 M³ para bote material excavado"),
    ]
    for row, cod, param, val, und, desc in datos_gen:
        c(ws, row, 1, cod,   bg=VLBLUE, fc=FC_B, sz=10, halign="center")
        c(ws, row, 2, param, bg=VLBLUE, fc=FC_B, sz=10)
        c(ws, row, 3, val,   bg=YELLOW, fc=FC_BL, bold=True, sz=10, halign="center")
        c(ws, row, 4, und,   bg=VLBLUE, fc=FC_B, sz=10, halign="center")
        c(ws, row, 5, None,  bg=WHITE)
        c(ws, row, 6, None,  bg=WHITE)
        c(ws, row, 7, None,  bg=WHITE)
        c(ws, row, 8, desc,  bg=WHITE, fc=FC_B, sz=10)
        rh(ws, row, 16.5)

    # Filas 12-13: espaciadores
    fill_row(ws, 12, 8, WHITE); rh(ws, 12, 7.5)
    fill_row(ws, 13, 8, WHITE); rh(ws, 13, 7.5)

    # ── Sección A – Acera Perimetral (filas 14-29) ────────────────────────
    mc(ws, "A14:H14")
    c(ws, 14, 1, "A.  ACERA PERIMETRAL  (Hormigón e=0.10m – Malla Electrosoldada D2.3 15×15)",
      bg=LBLUE, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 14, 19.5)
    for col in range(2, 9): ws.cell(row=14, column=col).fill = pf(LBLUE)

    for col, txt in enumerate(["Cant.","Descripción / Zona","L (m)","W (m)","e/H (m)","Área (M²)","Und.","Fórmula / Nota"], 1):
        c(ws, 15, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 15, 18)

    tramos = [
        (16, 1, "Zona Norte – Tramo A-1 (Frente parqueo lado N)", 42.4,  "=$C$6", "=A16*C16*D16", "C×L×W | L=42.40m, W=Std"),
        (17, 1, "Zona Norte – Tramo A-2 (Continuación lado N)",   28.6,  "=$C$6", "=A17*C17*D17", "C×L×W | L=28.60m, W=Std"),
        (18, 1, "Zona Sur – Tramo B-1 (Frente parqueo lado S)",   41.2,  "=$C$6", "=A18*C18*D18", "C×L×W | L=41.20m, W=Std"),
        (19, 1, "Zona Sur – Tramo B-2 (Ala sur)",                 14,    "=$C$6", "=A19*C19*D19", "C×L×W | L=14.00m, W=Std"),
        (20, 1, "Zona Este – Tramo C-1",                          7.2,   "=$C$6", "=A20*C20*D20", "C×L×W | L=7.20m, W=Std"),
        (21, 1, "Zona Este – Tramo C-2 (Acceso lateral)",         6.8,   "=$C$6", "=A21*C21*D21", "C×L×W | L=6.80m, W=Std"),
        (22, 1, "Zona Oeste – Tramo D-1 (Lateral parqueo)",       36.98, "=$C$6", "=A22*C22*D22", "C×L×W | L=36.98m, W=Std"),
        (23, 1, "Acceso Peatonal – Ensanche E-1 (ancho 1.20m)",   7.7,   "=$C$6", "=A23*C23*D23", "C×L×W | L=7.70m, W=Std"),
        (24, 1, "Acceso Peatonal – Ensanche E-2 (ancho 1.40m)",   4,     "=$C$7", "=A24*C24*D24", "C×L×W | L=4.00m, W=Alt 1.40m"),
        (25, 1, "Entrada Vehicular – Tramo F-1 (ancho 2.40m)",    6,     "=$C$8", "=A25*C25*D25", "C×L×W | L=6.00m, W=Veh 2.40m"),
        (26, 1, "Zona Complementaria – Tramo G-1",                32.2,  "=$C$6", "=A26*C26*D26", "C×L×W | L=32.20m, W=Std"),
        (27, 1, "Zona Complementaria – Tramo G-2 (cierre)",       10.5,  "=$C$6", "=A27*C27*D27", "C×L×W | L=10.50m, W=Std"),
    ]
    for row, cant, desc, L, W, formula, nota in tramos:
        bg = LGRAY if row % 2 == 0 else WHITE
        c(ws, row, 1, cant,    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 2, desc,    bg=bg, fc=FC_B, sz=10)
        c(ws, row, 3, L,       bg=bg, fc=FC_BL, sz=10, halign="center")
        c(ws, row, 4, W,       bg=bg, fc=FC_G, sz=10, halign="center")
        c(ws, row, 5, "-",     bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 6, formula, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 7, "M²",    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 8, nota,    bg=bg, fc=FC_B, sz=9)
        rh(ws, row, 18)

    # Fila 28: espaciador
    fill_row(ws, 28, 8, WHITE); rh(ws, 28, 6)

    mc(ws, "A29:E29")
    c(ws, 29, 1, "TOTAL ACERA PERIMETRAL  →  Item 3.01  (→ PRESUPUESTO Cant.)",
      bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center"); rh(ws, 29, 21.8)
    for col in [2, 3, 4, 5]: ws.cell(row=29, column=col).fill = pf(NAVY)
    c(ws, 29, 6, "=SUM(F16:F27)", bg=NAVY, fc=FC_W, bold=True, sz=10, numfmt='#,##0.00', halign="right")
    c(ws, 29, 7, "M²",            bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    c(ws, 29, 8, "→ PRESUPUESTO!C20  |  Confirmación: 293.10 M² aprox.",
      bg=NAVY, fc=FC_OR, sz=9)

    # Fila 30: espaciador
    fill_row(ws, 30, 8, WHITE); rh(ws, 30, 7.5)

    # ── Sección B – Relleno (filas 31-33) ────────────────────────────────
    mc(ws, "A31:H31")
    c(ws, 31, 1, "B.  RELLENO DE REPOSICIÓN – Granzote Granulado Bajo Aceras e=10 cm",
      bg=LBLUE, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 31, 19.5)
    for col in range(2, 9): ws.cell(row=31, column=col).fill = pf(LBLUE)

    for col, txt in enumerate(["Cant.","Descripción","Total Acera (M²)","Espesor (m)","–","Vol. (M³C)","Und.","Fórmula / Nota"], 1):
        c(ws, 32, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 32, 19.5)

    c(ws, 33, 1, 1,    bg=LGRAY, fc=FC_B, sz=10, halign="center")
    c(ws, 33, 2, "Relleno Granzote 3/4\" – Bajo Acera Perimetral (e=10cm prom.)", bg=LGRAY, fc=FC_B, sz=10)
    c(ws, 33, 3, "=F29",   bg=LGRAY, fc=FC_G, sz=10, halign="center", numfmt='#,##0.00')
    c(ws, 33, 4, "=$C$9",  bg=LGRAY, fc=FC_G, sz=10, halign="center")
    c(ws, 33, 5, "–",      bg=LGRAY, fc=FC_B, sz=10, halign="center")
    c(ws, 33, 6, "=C33*D33", bg=LGRAY, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, 33, 7, "M³C",   bg=LGRAY, fc=FC_B, sz=10, halign="center")
    c(ws, 33, 8, "Fórmula: Total_Acera(F29) × Espesor_Acera(C9) = Vol.Relleno | → PRESUPUESTO!C17",
      bg=LGRAY, fc=FC_B, sz=9)
    rh(ws, 33, 18)

    fill_row(ws, 34, 8, WHITE); rh(ws, 34, 7.5)

    # ── Sección C – Excavaciones (filas 35-41) ────────────────────────────
    mc(ws, "A35:H35")
    c(ws, 35, 1, "C.  EXCAVACIONES DIVERSAS – Corte Manual en Zonas con Desnivel",
      bg=LBLUE, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 35, 19.5)
    for col in range(2, 9): ws.cell(row=35, column=col).fill = pf(LBLUE)

    for col, txt in enumerate(["Cant.","Descripción / Zona","Área (M²)","Prof. (m)","–","Vol. (M³N)","Und.","Fórmula / Nota"], 1):
        c(ws, 36, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 36, 16.5)

    excav = [
        (37, 1, "Corte en zonas con desnivel >0.25m (áreas irregulares perímetro)", 14.1, 0.25,
         "=A37*C37*D37", "C×Área×Prof = 1×14.10×0.25 = 3.53 M³N"),
        (38, 1, "Corte en zonas con desnivel ≤0.20m (ajuste de niveles general)",   10,   0.2,
         "=A38*C38*D38", "C×Área×Prof = 1×10.00×0.20 = 2.00 M³N"),
        (39, 1, "Excavación adicional bajo badens (prof. extra vs. acera e=15cm)",
         "=F52/$C$10*0.15", 1, "=A39*C39*D39", "Vol_Baden(F52)/Esp_Badén(C10)×0.15m extra = Var."),
    ]
    for row, cant, desc, area, prof, formula, nota in excav:
        bg = LGRAY if row % 2 != 0 else WHITE
        c(ws, row, 1, cant,    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 2, desc,    bg=bg, fc=FC_B, sz=10)
        c(ws, row, 3, area,    bg=bg, fc=FC_BL if not isinstance(area, str) else FC_G,
          sz=10, halign="center", numfmt='#,##0.00')
        c(ws, row, 4, prof,    bg=bg, fc=FC_BL, sz=10, halign="center")
        c(ws, row, 5, "–",     bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 6, formula, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 7, "M³N",   bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 8, nota,    bg=bg, fc=FC_B, sz=9)
        rh(ws, row, 18)

    fill_row(ws, 40, 8, WHITE); rh(ws, 40, 6)

    mc(ws, "A41:E41")
    c(ws, 41, 1, "TOTAL EXCAVACIONES DIVERSAS  →  Item 2.01  (→ PRESUPUESTO Cant.)",
      bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center"); rh(ws, 41, 19.5)
    for col in [2, 3, 4, 5]: ws.cell(row=41, column=col).fill = pf(NAVY)
    c(ws, 41, 6, "=SUM(F37:F39)", bg=NAVY, fc=FC_W, bold=True, sz=10, numfmt='#,##0.00', halign="right")
    c(ws, 41, 7, "M³N",           bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    c(ws, 41, 8, "→ PRESUPUESTO!C16  |  Confirmación: 7.55 M³N aprox.",
      bg=NAVY, fc=FC_OR, sz=9)

    fill_row(ws, 42, 8, WHITE); rh(ws, 42, 7.5)

    # ── Sección D – Bote (filas 43-45) ────────────────────────────────────
    mc(ws, "A43:H43")
    c(ws, 43, 1, "D.  BOTE MATERIAL SOBRANTE – Camión Volteo 8 M³",
      bg=LBLUE, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 43, 19.5)
    for col in range(2, 9): ws.cell(row=43, column=col).fill = pf(LBLUE)

    for col, txt in enumerate(["Cant.","Descripción","Parámetro","–","–","Uds","Und.","Nota"], 1):
        c(ws, 44, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 44, 18)

    c(ws, 45, 1, "=$C$11", bg=LGRAY, fc=FC_G, sz=10, halign="center")
    c(ws, 45, 2, "Viajes de Camión Volteo 8M³ (Material Excavado)", bg=LGRAY, fc=FC_B, sz=10)
    c(ws, 45, 3, "Dato Generales: NBOT", bg=LGRAY, fc=FC_B, sz=10, halign="center")
    c(ws, 45, 4, None, bg=LGRAY); c(ws, 45, 5, None, bg=LGRAY)
    c(ws, 45, 6, "=$C$11", bg=LGRAY, fc=FC_G, sz=10, halign="center", numfmt='#,##0')
    c(ws, 45, 7, "Uds",    bg=LGRAY, fc=FC_B, sz=10, halign="center")
    c(ws, 45, 8, "Referencia Datos Generales C11 → PRESUPUESTO!C18", bg=LGRAY, fc=FC_B, sz=9)
    rh(ws, 45, 18)

    fill_row(ws, 46, 8, WHITE); rh(ws, 46, 7.5)

    # ── Sección E – Badens (filas 47-52) ──────────────────────────────────
    mc(ws, "A47:H47")
    c(ws, 47, 1, "E.  BADENS – Hormigón Armado e=0.25m – Malla Electrosoldada 15×15 – Frotado + Liso Centro",
      bg=LBLUE, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 47, 19.5)
    for col in range(2, 9): ws.cell(row=47, column=col).fill = pf(LBLUE)

    for col, txt in enumerate(["Cant.","Descripción / Ubicación","L (m)","W (m)","e (m)","Vol. (M³)","Und.","Fórmula / Nota"], 1):
        c(ws, 48, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 48, 16.5)

    badens = [
        (49, 1, "Badén No.1 – Entrada Principal Parqueo (Norte)", 3,    2, "=$C$10",
         "=A49*C49*D49*E49", "C×L×W×e | 1×3.00×2.00×0.25 = 1.500 M³"),
        (50, 1, "Badén No.2 – Entrada Secundaria 1 (Este)",       2.25, 2, "=$C$10",
         "=A50*C50*D50*E50", "C×L×W×e | 1×2.25×2.00×0.25 = 1.125 M³"),
        (51, 1, "Badén No.3 – Entrada Secundaria 2 (Sur)",        1.5,  2, "=$C$10",
         "=A51*C51*D51*E51", "C×L×W×e | 1×1.50×2.00×0.25 = 0.750 M³"),
    ]
    for row, cant, desc, L, W, e, formula, nota in badens:
        bg = LGRAY if row % 2 != 0 else WHITE
        c(ws, row, 1, cant,    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 2, desc,    bg=bg, fc=FC_B, sz=10)
        c(ws, row, 3, L,       bg=bg, fc=FC_BL, sz=10, halign="center")
        c(ws, row, 4, W,       bg=bg, fc=FC_BL, sz=10, halign="center")
        c(ws, row, 5, e,       bg=bg, fc=FC_G, sz=10, halign="center")
        c(ws, row, 6, formula, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.000')
        c(ws, row, 7, "M³",    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 8, nota,    bg=bg, fc=FC_B, sz=9)
        rh(ws, row, 18)

    mc(ws, "A52:E52")
    c(ws, 52, 1, "TOTAL BADENS (Hormigón Armado)  →  Item 3.02  (→ PRESUPUESTO Cant.)",
      bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center"); rh(ws, 52, 21.8)
    for col in [2, 3, 4, 5]: ws.cell(row=52, column=col).fill = pf(NAVY)
    c(ws, 52, 6, "=SUM(F49:F51)", bg=NAVY, fc=FC_W, bold=True, sz=10, numfmt='#,##0.000', halign="right")
    c(ws, 52, 7, "M³",            bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    c(ws, 52, 8, "→ PRESUPUESTO!C21  |  Confirmación: 3.375 M³",
      bg=NAVY, fc=FC_OR, sz=9)

    fill_row(ws, 53, 8, WHITE); rh(ws, 53, 7.5)

    # ── Sección F – Resumen (filas 54-60) ─────────────────────────────────
    mc(ws, "A54:H54")
    c(ws, 54, 1, "F.  RESUMEN DE VOLUMETRÍAS  –  Valores Referenciados en PRESUPUESTO",
      bg=NAVY, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 54, 21.8)
    for col in range(2, 9): ws.cell(row=54, column=col).fill = pf(NAVY)

    for col, txt in enumerate(["Item","Partida","Cant. Calculada","Und.","Ref. Celda","Cant. Original","Diferencia","Status"], 1):
        c(ws, 55, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 55, 18)

    resumen_vol = [
        (56, "3.01", "Acera Perimetral", "=F29",  "M²",   "F29", 293.1,  "=F29-F56",  '=IF(ABS(G56)<0.1,"✔ OK","Revisar")'),
        (57, "2.02", "Relleno Granzote", "=F33",  "M³C",  "F33", 29.31,  "=F33-F57",  '=IF(ABS(G57)<0.1,"✔ OK","Revisar")'),
        (58, "2.01", "Excavaciones",     "=F41",  "M³N",  "F41", 7.55,   "=F41-F58",  '=IF(ABS(G58)<0.1,"✔ OK","Revisar")'),
        (59, "2.03", "Bote Material",    "=F45",  "Uds",  "F45", 2,      "=F45-F59",  '=IF(ABS(G59)<0.1,"✔ OK","Revisar")'),
        (60, "3.02", "Badens",           "=F52",  "M³",   "F52", 3.375,  "=F52-F60",  '=IF(ABS(G60)<0.1,"✔ OK","Revisar")'),
    ]
    for row, item, partida, calc, und, ref, orig, diff, status in resumen_vol:
        bg = LGRAY if row % 2 == 0 else WHITE
        c(ws, row, 1, item,   bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 2, partida,bg=bg, fc=FC_B, sz=10)
        c(ws, row, 3, calc,   bg=bg, fc=FC_G, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 4, und,    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 5, ref,    bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 6, orig,   bg=bg, fc=FC_BL, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 7, diff,   bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 8, status, bg=bg, fc=FC_B, sz=10, halign="center")
        rh(ws, row, 16.5)


# ══════════════════════════════════════════════════════════════════════════════
#  HOJA 3 – ANALISIS DE COSTOS
# ══════════════════════════════════════════════════════════════════════════════

def _ac_header(ws, row, text, bg=NAVY):
    mc(ws, f"A{row}:J{row}")
    c(ws, row, 1, text, bg=bg, fc=FC_W, bold=True, sz=11 if bg==NAVY else 10, halign="center")
    for col in range(2, 11): ws.cell(row=row, column=col).fill = pf(bg)

def _ac_subheader(ws, row, code, text, nota=""):
    """Fila de ítem (SKYBLUE)."""
    mc(ws, f"B{row}:I{row}")
    c(ws, row, 1, code, bg=SKYBLUE, fc=FC_B, bold=True, sz=10, halign="center")
    c(ws, row, 2, text, bg=SKYBLUE, fc=FC_B, bold=True, sz=10)
    for col in range(3, 10): ws.cell(row=row, column=col).fill = pf(SKYBLUE)
    c(ws, row, 10, nota, bg=SKYBLUE, fc=FC_B, sz=9)
    rh(ws, row, 25.5)

def _ac_subsection(ws, row, text):
    """Encabezado de subsección 'Materiales y Equipos' / 'Mano de Obra'."""
    c(ws, row, 1, text, bg=DGRAY, fc=FC_B, bold=True, sz=10)
    for col in range(2, 11):
        ws.cell(row=row, column=col).fill = pf(DGRAY)
        ws.cell(row=row, column=col).border = bd()
    rh(ws, row, 15.8)

def _ac_item(ws, row, desc, cant, und, pu, itbis, supplier=""):
    """Fila de material/servicio."""
    bg = WHITE if row % 2 != 0 else LGRAY
    c(ws, row, 1, None,   bg=bg)
    c(ws, row, 2, desc,   bg=bg, fc=FC_B, sz=10)
    c(ws, row, 3, cant,   bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.000')
    c(ws, row, 4, und,    bg=bg, fc=FC_B, sz=10, halign="center")
    c(ws, row, 5, pu,     bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 6, itbis,  bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 7, f"=C{row}*E{row}", bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 8, f"=C{row}*F{row}", bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 9, f"=G{row}+H{row}", bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 10, supplier, bg=bg, fc=FC_B, sz=9)
    rh(ws, row, 16.5)

def _ac_mo(ws, row, desc, cant, und, salario):
    """Fila de mano de obra (sin ITBIS)."""
    bg = WHITE if row % 2 != 0 else LGRAY
    c(ws, row, 1, None,    bg=bg)
    c(ws, row, 2, desc,    bg=bg, fc=FC_B, sz=10)
    c(ws, row, 3, cant,    bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.000')
    c(ws, row, 4, und,     bg=bg, fc=FC_B, sz=10, halign="center")
    c(ws, row, 5, salario, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 6, 0,       bg=bg, fc=FC_B, sz=10, halign="right")
    c(ws, row, 7, f"=C{row}*E{row}", bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 8, 0,       bg=bg, fc=FC_B, sz=10, halign="right")
    c(ws, row, 9, f"=G{row}", bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
    c(ws, row, 10, None,   bg=bg)
    rh(ws, row, 16.5)

def _ac_total(ws, row, label, g_start, g_end, h_start, h_end, ref=""):
    mc(ws, f"A{row}:F{row}")
    c(ws, row, 1, label, bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    for col in [2, 3, 4, 5, 6]: ws.cell(row=row, column=col).fill = pf(NAVY)
    c(ws, row, 7, f"=SUM(G{g_start}:G{g_end})", bg=NAVY, fc=FC_W, bold=True, sz=10,
      halign="right", numfmt='#,##0.00')
    c(ws, row, 8, f"=SUM(H{h_start}:H{h_end})", bg=NAVY, fc=FC_W, bold=True, sz=10,
      halign="right", numfmt='#,##0.00')
    c(ws, row, 9, f"=G{row}+H{row}", bg=NAVY, fc=FC_W, bold=True, sz=10,
      halign="right", numfmt='#,##0.00')
    c(ws, row, 10, ref, bg=NAVY, fc=FC_W, sz=9)
    rh(ws, row, 19.5)

def sheet_analisis(wb):
    ws = wb.create_sheet("ANALISIS DE COSTOS")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"

    cw(ws, {"A": 12, "B": 52, "C": 9, "D": 7, "E": 13, "F": 12,
             "G": 14, "H": 13, "I": 14, "J": 28})

    # ── Encabezados (filas 1-4) ───────────────────────────────────────────
    mc(ws, "A1:J1")
    c(ws, 1, 1, "ANÁLISIS DE COSTOS UNITARIOS  |  Jun-2026  |  Fuentes: ConstruCosto RD, ASODEFE, ONE-ICDV",
      bg=NAVY, fc=FC_W, bold=True, sz=12, halign="center"); rh(ws, 1, 25.5)
    for col in range(2, 11): ws.cell(row=1, column=col).fill = pf(NAVY)

    mc(ws, "A2:J2")
    c(ws, 2, 1, "Precios de Mercado Santo Domingo – Junio 2026.  Normativa: ACI 318-19 | ASCE 7-22 | MOPC RD",
      bg=BLUE, fc=FC_W, sz=10, halign="center"); rh(ws, 2, 18)
    for col in range(2, 11): ws.cell(row=2, column=col).fill = pf(BLUE)

    fill_row(ws, 3, 10, WHITE); rh(ws, 3, 7.5)

    for col, txt in enumerate(["COD.","DESCRIPCIÓN","CANT","UND","PU (RD$)","ITBIS (RD$)","SUBTOTAL","SUBT. ITBIS","TOTAL","SUPLIDOR REF."], 1):
        c(ws, 4, col, txt, bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 4, 19.5)

    fill_row(ws, 5, 10, WHITE); rh(ws, 5, 6)

    # ══ 100 – PRELIMINARES ════════════════════════════════════════════════
    _ac_header(ws, 6, "100   PRELIMINARES", LBLUE); rh(ws, 6, 19.5)
    _ac_subheader(ws, 7, "1.01", "CONTROL TOPOGRÁFICO – Replanteo y Charrancha de Aceras Perimetrales",
                  "Volumen Análisis: 1 PA")
    _ac_subsection(ws, 8, "  Materiales y Equipos")

    items_101_mat = [
        (9,  "Brigada Topográfica con Equipo GPS + Nivel Electrónico", 0.5,  "DIA", 26000,   4680,     "Topógrafos RD"),
        (10, "Estacas de madera 2\"×2\"×1m + jalones",                 12,   "UND", 50,       9,        "Ferretería"),
        (11, "Hilo de gangorra (rollo 100m)",                          2,    "UND", 148.31,   26.6958,  "Ferretería"),
        (12, "Pintura de marcado (rojo/blanco) + cal 20kg",            2,    "UND", 300,       54,       "Ferretería"),
        (13, "Cinta métrica 50m (uso prorrateo)",                      0.1,  "UND", 1368.64,  246.3552, "Surtek/Promart"),
        (14, "Movilización, combustible y gastos varios",              1,    "PA",  1790,      322.2,    ""),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_101_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 15, "  Mano de Obra  (sin ITBIS – conforme Ley Laboral RD)")

    items_101_mo = [
        (16, "Maestro de Obra / Supervisor", 1,    "DIA", 2941.78),
        (17, "Peón (asistente topógrafo)",   2,    "DIA", 980.59),
    ]
    for row, desc, cant, und, sal in items_101_mo:
        _ac_mo(ws, row, desc, cant, und, sal)

    mc(ws, "A18:F18")
    _ac_total(ws, 18, "TOTAL / PA  →  Item 1.01 (ref. PRESUPUESTO E14)", 9, 17, 9, 17,
              ""); fill_row(ws, 19, 10, WHITE); rh(ws, 19, 7.5)

    # ══ 200 – MOVIMIENTO DE TIERRAS ═══════════════════════════════════════
    _ac_header(ws, 20, "200   MOVIMIENTO DE TIERRAS", LBLUE); rh(ws, 20, 21.8)
    _ac_subheader(ws, 21, "2.01", "EXCAVACIONES DIVERSAS – Corte Manual con Herramientas",
                  "Volumen Análisis: 1 M³N")
    _ac_subsection(ws, 22, "  Materiales y Equipos")

    items_201_mat = [
        (23, "Picos y palas (desgaste prorrateo 6 meses)",         0.12,  "UND", 850,     153,       "Ferretería"),
        (24, "Carretilla metálica Surtek 5.5P3 (uso)",             0.05,  "UND", 4961.86, 893.1348,  "Surtek"),
        (25, "Tablones 2\"×4\"×10 caminos (3 usos)",               0.5,   "PT",  143.22,  25.7796,   "Maderas RD"),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_201_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 26, "  Mano de Obra")
    items_201_mo = [
        (27, "Peón – Excavación manual",       0.3,   "DIA", 980.59),
        (28, "Carretillero / acarreo",          0.15,  "DIA", 980.59),
        (29, "Capataz de obra (superv.)",       0.025, "DIA", 2334.67),
    ]
    for row, desc, cant, und, sal in items_201_mo:
        _ac_mo(ws, row, desc, cant, und, sal)

    mc(ws, "A30:F30")
    _ac_total(ws, 30, "TOTAL / M³N  →  Item 2.01 (ref. PRESUPUESTO E16)", 23, 29, 23, 29)
    fill_row(ws, 31, 10, WHITE); rh(ws, 31, 7.5)

    _ac_subheader(ws, 32, "2.02", "RELLENO REPOSICIÓN – Granzote Granulado 3/4\" Bajo Aceras e=10cm (Compactado)",
                  "Volumen Análisis: 1 M³C")
    _ac_subsection(ws, 33, "  Materiales y Equipos")
    items_202_mat = [
        (34, "Granzote granulado 3/4\" (F. esponj. 1.25)",        1.25,  "M³",  511,    91.98,   "Canteras RD"),
        (35, "Agua para compactación",                             25,    "GL",  1.5,    0.27,    "CAASD"),
        (36, "Compactador de placa (alquiler)",                    0.045, "DIA", 3200,   576,     "AlquiTool"),
        (37, "Herramientas menores (pala, rastrillos)",            1,     "PA",  12,     2.16,    ""),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_202_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 38, "  Mano de Obra")
    items_202_mo = [
        (39, "Peón – regado y nivelado",         0.08,  "DIA", 980.59),
        (40, "Operador compactador",              0.045, "DIA", 1450),
        (41, "Maestro de Obra (supervisión)",     0.005, "DIA", 2941.78),
    ]
    for row, desc, cant, und, sal in items_202_mo:
        _ac_mo(ws, row, desc, cant, und, sal)

    mc(ws, "A42:F42")
    _ac_total(ws, 42, "TOTAL / M³C  →  Item 2.02 (ref. PRESUPUESTO E17)", 34, 41, 34, 41)
    fill_row(ws, 43, 10, WHITE); rh(ws, 43, 7.5)

    _ac_subheader(ws, 44, "2.03", "BOTE MATERIAL SOBRANTE – Camión Volteo 8 M³ c/Chofer",
                  "Volumen Análisis: 1 Ud (viaje)")
    _ac_subsection(ws, 45, "  Servicios y Equipos")
    items_203_mat = [
        (46, "Alquiler Camión Volteo 8M³ c/chofer (3 horas mín.)", 1, "VJE", 3728.81, 671.1858, "Transportes RD"),
        (47, "Pago descarga – Vertedero/Relleno Sanitario",        1, "VJE", 847.46,  152.5428, "ADN/Ayto"),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_203_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 48, "  Mano de Obra")
    _ac_mo(ws, 49, "Peón – Carga y acomodo", 1, "VJE", 923.73)

    mc(ws, "A50:F50")
    _ac_total(ws, 50, "TOTAL / Ud  →  Item 2.03 (ref. PRESUPUESTO E18)", 46, 49, 46, 49)
    fill_row(ws, 51, 10, WHITE); rh(ws, 51, 7.5)

    # ══ 300 – HORMIGÓN ARMADO ═════════════════════════════════════════════
    _ac_header(ws, 52, "300   HORMIGÓN ARMADO  –  f'c = 210 Kg/cm²  |  Fy = 4,200 Kg/cm²", LBLUE)
    rh(ws, 52, 21.8)
    _ac_subheader(ws, 53, "3.01",
                  "ACERA HORMIGÓN e=0.10m – Malla Electrosoldada D2.3 15×15 – Frotado – H210 Kg/cm²",
                  "Volumen Análisis: 1 M²")
    _ac_subsection(ws, 54, "  Materiales y Equipos  (referencia precios ConstruCosto.do MAYO-2026)")

    items_301_mat = [
        (55, "Cemento Gris Portland (H210: 10 FDA/m³ × e=0.105m)",    1.05,  "FDA", 461.86,   83.1348,   "CEMEX/Cibao"),
        (56, "Arena Itabo gruesa lavada (0.55 M³E/m³ × 0.105)",       0.058, "M³E", 1398.31,  251.6958,  "Arena RD"),
        (57, "Grava 3/4\" (0.51 M³E/m³ × 0.105)",                    0.054, "M³E", 1398.31,  251.6958,  "Canteras RD"),
        (58, "Agua (60 GL/m³ × 0.105m³)",                             6.3,   "GL",  1.5,      0.27,      "CAASD"),
        (59, "Malla Electrosoldada D2.3 15×15 (solapas 10%)",         1.1,   "M²",  262.71,   47.2878,   "Ferrasa/Gerdau"),
        (60, "Encofrado lateral acera – tablón 2\"×4\" (3 usos)",     0.8,   "ML",  84.75,    15.255,    "Maderas RD"),
        (61, "Clavos dulce 2.5\" (desmolde)",                         0.1,   "LB",  44.07,    7.9326,    "Ferretería"),
        (62, "Curado químico Antisol (1 mano)",                        1,     "M²",  22.03,    3.9654,    "Sika/Caparol"),
        (63, "Separadores plásticos 1.5cm",                            3,     "UND", 5.08,     0.9144,    "Plásticos RD"),
        (64, "Herramientas y equipo menor (llanas, reglas, nivel)",    1,     "PA",  33.9,     6.102,     ""),
        (65, "Alquiler ligadora 2 fundas (prorrateo)",                 0.006, "DIA", 2309.32,  415.6776,  "AlquiTool"),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_301_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 66, "  Mano de Obra")
    items_301_mo = [
        (67, "Vaciador – Terminador Frotado (T3)",    0.05,  "DIA", 1636.8),
        (68, "Palero / Cementero (TC)",                0.04,  "DIA", 1072.85),
        (69, "Carretillero (TC)",                      0.035, "DIA", 1072.85),
        (70, "Peón (TC)",                              0.08,  "DIA", 980.59),
        (71, "Maestro de Obras (supervisor)",          0.012, "DIA", 2941.78),
        (72, "M.O. Encofrado (montaje/desmontaje)",    0.8,   "ML",  160.51),
    ]
    for row, desc, cant, und, sal in items_301_mo:
        _ac_mo(ws, row, desc, cant, und, sal)

    _ac_total(ws, 73, "TOTAL / M²  →  Item 3.01 (ref. PRESUPUESTO E20)", 55, 72, 55, 72)
    fill_row(ws, 74, 10, WHITE); rh(ws, 74, 7.5)

    _ac_subheader(ws, 75,
                  "3.02",
                  "BADÉN e=0.25m – Malla Electrosoldada D2.3 15×15 – Frotado + Centro Liso – H210 Kg/cm²",
                  "Volumen Análisis: 1 M³")
    _ac_subsection(ws, 76, "  Materiales y Equipos  (por M³ de Badén – área equiv. 4.0 M² c/ solapas)")

    items_302_mat = [
        (77, "Cemento Gris Portland (H210: 10 FDA/m³ + 10%)",  11,    "FDA", 461.86,   83.1348,   "CEMEX/Cibao"),
        (78, "Arena Itabo gruesa lavada (0.55 M³E/m³ × 1.1)",  0.605, "M³E", 1398.31,  251.6958,  "Arena RD"),
        (79, "Grava 3/4\" (0.51 M³E/m³ × 1.1)",               0.561, "M³E", 1398.31,  251.6958,  "Canteras RD"),
        (80, "Agua (60 GL/m³ × 1.10)",                          66,    "GL",  1.5,      0.27,      "CAASD"),
        (81, "Malla Electrosoldada D2.3 15×15 (4.40 M²/M³)",   4.4,   "M²",  262.71,   47.2878,   "Ferrasa/Gerdau"),
        (82, "Encofrado complejo badén – tablón+tornapunta",    8,     "ML",  84.75,    15.255,    "Maderas RD"),
        (83, "Clavos dulce 3\"",                                0.4,   "LB",  44.07,    7.9326,    "Ferretería"),
        (84, "Curado químico Antisol (4.0 M²/M³)",              4,     "M²",  22.03,    3.9654,    "Sika/Caparol"),
        (85, "Aditivo impermeabilizante/sellador (juntas)",     1,     "PA",  735.59,   132.4062,  "Sika/BASF"),
        (86, "Separadores plásticos 2cm",                       12,    "UND", 5.08,     0.9144,    ""),
        (87, "Herramientas y equipo menor",                     1,     "PA",  49.15,    8.847,     ""),
        (88, "Alquiler ligadora 2 fundas",                      0.055, "DIA", 2309.32,  415.6776,  "AlquiTool"),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_302_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 89, "  Mano de Obra")
    items_302_mo = [
        (90, "Vaciador – Terminador Frotado (T3)",              0.2,  "DIA", 1636.8),
        (91, "Palero / Cementero (TC)",                          0.12, "DIA", 1072.85),
        (92, "Peón (TC)",                                        0.18, "DIA", 980.59),
        (93, "Maestro de Obras (supervisor)",                    0.04, "DIA", 2941.78),
        (94, "M.O. Encofrado complejo (mont./desmontaje)",       8,    "ML",  160.51),
        (95, "M.O. Acabado liso central y frotado especializado",0.25, "DIA", 1636.8),
    ]
    for row, desc, cant, und, sal in items_302_mo:
        _ac_mo(ws, row, desc, cant, und, sal)

    _ac_total(ws, 96, "TOTAL / M³  →  Item 3.02 (ref. PRESUPUESTO E21)", 77, 95, 77, 95)
    fill_row(ws, 97, 10, WHITE); rh(ws, 97, 7.5)

    # ══ 400 – MISCELÁNEOS ════════════════════════════════════════════════
    _ac_header(ws, 98, "400   MISCELÁNEOS", LBLUE); rh(ws, 98, 21.8)
    _ac_subheader(ws, 99, "4.01", "LIMPIEZA CONTINUA Y FINAL DE OBRA  (Incluye Bote de Residuos)",
                  "Volumen Análisis: 1 PA")
    _ac_subsection(ws, 100, "  Materiales y Servicios")

    items_401_mat = [
        (101, "Bolsas plásticas resistentes 200 Uds",         2,    "PQT", 169.49, 30.5082,  "Multisuper"),
        (102, "Escobas industriales / rastrillos",             4,    "UND", 135.59, 24.4062,  "Ferretería"),
        (103, "Carretilla limpieza (uso prorrateo)",           0.03, "UND", 4961.86,893.1348, "Surtek"),
        (104, "Camión volteo bote residuos finales",           1,    "VJE", 4800,   864,      "Transportes"),
    ]
    for row, desc, cant, und, pu, itbis, sup in items_401_mat:
        _ac_item(ws, row, desc, cant, und, pu, itbis, sup)

    _ac_subsection(ws, 105, "  Mano de Obra")
    items_401_mo = [
        (106, "Peones limpieza (2 peones × 3 días)", 6, "DIA", 980.59),
        (107, "Capataz / supervisor limpieza",        1, "DIA", 2334.67),
    ]
    for row, desc, cant, und, sal in items_401_mo:
        _ac_mo(ws, row, desc, cant, und, sal)

    mc(ws, "A108:F108")
    _ac_total(ws, 108, "TOTAL / PA  →  Item 4.01 (ref. PRESUPUESTO E23)", 101, 107, 101, 107)

    fill_row(ws, 109, 10, WHITE); rh(ws, 109, 7.5)

    # ── Comparativo (filas 110-120) ────────────────────────────────────────
    mc(ws, "A110:J110")
    c(ws, 110, 1, "COMPARATIVO: PRECIO DE ANÁLISIS vs. PRECIO DE CONTRATO (PRESUPUESTO)",
      bg=NAVY, fc=FC_W, bold=True, sz=11, halign="center"); rh(ws, 110, 21.8)
    for col in range(2, 11): ws.cell(row=110, column=col).fill = pf(NAVY)

    for col, txt in enumerate(["Item","Partida","Und.","P. Análisis (RD$)","P. Contrato (RD$)","Diferencia","Difer. %","","","Nota"], 1):
        c(ws, 111, col, txt, bg=BLUE, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 111, 18)

    comparativo = [
        (112, "1.01", "Control Topográfico",  "PA",   "=I18",  25000,   "Precio alzado (PA) – diferencia absorbe overhead contratista"),
        (113, "2.01", "Excavaciones",          "M³N",  "=I30",  825,     "Precio de mercado jun-2026"),
        (114, "2.02", "Relleno Granzote",       "M³C",  "=I42",  1137.83, "Incluye suministro+compactación"),
        (115, "2.03", "Bote Material",          "Ud",   "=I50",  5500,    "Por viaje camión volteo 8M³"),
        (116, "3.01", "Acera Hormigón",         "M²",   "=I73",  1798.16, "Ref. ConstruCosto D2.3 15×15"),
        (117, "3.02", "Badén",                  "M³",   "=I96",  16352.78,"Geom. compleja + acabados"),
        (118, "4.01", "Limpieza Final",         "PA",   "=I108", 15000,   "Precio alzado (PA)"),
    ]
    for row, item, partida, und, analisis, contrato, nota in comparativo:
        bg = LGRAY if row % 2 == 0 else WHITE
        c(ws, row, 1, item,     bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 2, partida,  bg=bg, fc=FC_B, sz=10)
        c(ws, row, 3, und,      bg=bg, fc=FC_B, sz=10, halign="center")
        c(ws, row, 4, analisis, bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 5, contrato, bg=bg, fc=FC_BL, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 6, f"=E{row}-D{row}", bg=bg, fc=FC_B, sz=10, halign="right", numfmt='#,##0.00')
        c(ws, row, 7, f"=IF(D{row}<>0,(E{row}-D{row})/D{row},0)", bg=bg, fc=FC_B, sz=10,
          halign="right", numfmt='0.0%')
        c(ws, row, 8, None, bg=bg)
        c(ws, row, 9, None, bg=bg)
        c(ws, row, 10, nota, bg=bg, fc=FC_B, sz=9)
        rh(ws, row, 16.5)

    mc(ws, "A119:J119")
    c(ws, 119, 1, "* Nota: Diferencias entre Análisis y Precio de Contrato contemplan overhead del contratista, rendimientos propios y condiciones específicas de obra.",
      bg=ORANGE, fc=FC_B, italic=True, sz=9, halign="left", valign="center", wrap=True)
    for col in range(2, 11): ws.cell(row=119, column=col).fill = pf(ORANGE)
    rh(ws, 119, 9.8)

    fill_row(ws, 120, 10, WHITE); rh(ws, 120, 18)


# ══════════════════════════════════════════════════════════════════════════════
#  HOJA 4 – CRONOGRAMA
# ══════════════════════════════════════════════════════════════════════════════

def sheet_cronograma(wb):
    ws = wb.create_sheet("CRONOGRAMA")
    ws.sheet_view.showGridLines = False

    cw(ws, {"A": 8, "B": 48, "C": 9, "D": 9, "E": 9, "F": 9,
             "G": 9, "H": 9, "I": 9, "J": 9, "K": 18})

    mc(ws, "A1:K1")
    c(ws, 1, 1, "CRONOGRAMA DE OBRA  |  8 SEMANAS  |  ACERAS PERIMETRAL HOTEL JARAGUA",
      bg=NAVY, fc=FC_W, bold=True, sz=13, halign="center"); rh(ws, 1, 27.8)
    for col in range(2, 12): ws.cell(row=1, column=col).fill = pf(NAVY)

    mc(ws, "A2:K2")
    c(ws, 2, 1, "Ing. Wilton Díaz – CODIA 20798  |  Lantana Business Corp SRL.  |  Junio 2026",
      bg=BLUE, fc=FC_W, sz=10, halign="center"); rh(ws, 2, 18)
    for col in range(2, 12): ws.cell(row=2, column=col).fill = pf(BLUE)

    fill_row(ws, 3, 11, WHITE); rh(ws, 3, 7.5)

    for col, txt in enumerate(["ITEM","ACTIVIDAD","SEM 1","SEM 2","SEM 3","SEM 4","SEM 5","SEM 6","SEM 7","SEM 8","OBSERVACIONES"], 1):
        c(ws, 4, col, txt, bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 4, 19.5)

    # Actividades
    actividades = [
        (5,  None,    "FASE 1: TRABAJOS PREVIOS",              ["■",None,None,None,None,None,None,None], "Movilización y preparación"),
        (6,  "1.01",  "Control Topográfico",                   ["■",None,None,None,None,None,None,None], "Semana 1 – Replanteo completo"),
        (7,  None,    "FASE 2: MOVIMIENTO DE TIERRAS",          ["■","■",None,None,None,None,None,None],  ""),
        (8,  "2.01",  "Excavaciones Diversas",                  ["■","■",None,None,None,None,None,None],  "Zonas con desnivel"),
        (9,  "2.02",  "Relleno Granzote + Compactación",        ["■","■","■",None,None,None,None,None],   "Colocación por sectores"),
        (10, "2.03",  "Bote Material Sobrante",                 ["■","■",None,None,None,None,None,None],  "Simultáneo con excavación"),
        (11, None,    "FASE 3: HORMIGÓN ARMADO",                [None,None,"■","■","■","■",None,None],    ""),
        (12, "3.01",  "Acera Hormigón e=0.10m (por sectores)",  [None,None,"■","■","■","■",None,None],    "Mínimo 72h curado por sector"),
        (13, "3.02",  "Badens (Hormigón e=0.25m)",              [None,None,None,"■","■",None,None,None],  "Mínimo 72h curado p/uso veh."),
        (14, None,    "FASE 4: ACABADOS Y CIERRE",              [None,None,None,None,None,"■","■","■"],    ""),
        (15, "4.01",  "Limpieza Continua y Final",              [None,None,"■","■","■","■","■",None],     "Continua durante toda la obra"),
        (16, None,    "Inspección y Entrega Final",              [None,None,None,None,None,None,None,"■"], "Acta de recepción"),
        (17, None,    "Retención de Garantía",                   [None,None,None,None,None,None,None,"■"], "10% hasta liquidación final"),
    ]
    for row, item, act, sems, obs in actividades:
        is_fase = act.startswith("FASE") if act else True
        bg_row = SKYBLUE if is_fase else (LGRAY if row % 2 == 0 else WHITE)
        bold_row = is_fase
        c(ws, row, 1, item, bg=bg_row, fc=FC_B, bold=bold_row, sz=10, halign="center")
        c(ws, row, 2, act,  bg=bg_row, fc=FC_B, bold=bold_row, sz=10)
        for i, s in enumerate(sems, start=3):
            cell_bg = NAVY if s else bg_row
            c(ws, row, i, s, bg=cell_bg, fc=FC_W if s else FC_B, bold=bool(s), halign="center")
        c(ws, row, 11, obs, bg=bg_row, fc=FC_B, sz=9, italic=True)
        rh(ws, row, 19.5)

    mc(ws, "A18:B18")
    c(ws, 18, 1, "Referencia de Fechas", bg=VLBLUE, fc=FC_B, bold=True, sz=10)
    ws.cell(row=18, column=2).fill = pf(VLBLUE)
    for i, sem in enumerate(["Sem 1\n(días 1-5)","Sem 2\n(días 6-10)","Sem 3\n(días 11-15)",
                               "Sem 4\n(días 16-20)","Sem 5\n(días 21-25)","Sem 6\n(días 26-30)",
                               "Sem 7\n(días 31-35)","Sem 8\n(días 36-40)"], start=3):
        c(ws, 18, i, sem, bg=VLBLUE, fc=FC_B, sz=9, halign="center", wrap=True)
    c(ws, 18, 11, None, bg=VLBLUE)
    rh(ws, 18, 15.8)

    fill_row(ws, 19, 11, WHITE); rh(ws, 19, 9.8)

    mc(ws, "A20:K20")
    c(ws, 20, 1, "Nota: El cronograma es referencial. Los plazos definitivos serán establecidos en el Contrato de Obra. Duración total estimada: 8 semanas calendario.",
      bg=ORANGE, fc=FC_B, italic=True, sz=9, halign="left", valign="center", wrap=True)
    for col in range(2, 12): ws.cell(row=20, column=col).fill = pf(ORANGE)
    rh(ws, 20, 18)


# ══════════════════════════════════════════════════════════════════════════════
#  HOJA 5 – ESPECIFICACIONES
# ══════════════════════════════════════════════════════════════════════════════

def sheet_especificaciones(wb):
    ws = wb.create_sheet("ESPECIFICACIONES")
    ws.sheet_view.showGridLines = False

    cw(ws, {"A": 8, "B": 30, "C": 70})

    mc(ws, "A1:C1")
    c(ws, 1, 1, "ESPECIFICACIONES TÉCNICAS Y NORMATIVAS  |  Junio 2026  |  Lantana Business Corp SRL.",
      bg=NAVY, fc=FC_W, bold=True, sz=13, halign="center"); rh(ws, 1, 27.8)
    for col in [2, 3]: ws.cell(row=1, column=col).fill = pf(NAVY)

    mc(ws, "A2:C2")
    c(ws, 2, 1, "Ver hojas PRESUPUESTO y VOLUMETRIA para cálculos completos y vinculados.",
      bg=BLUE, fc=FC_W, sz=10, halign="center"); rh(ws, 2, 18)
    for col in [2, 3]: ws.cell(row=2, column=col).fill = pf(BLUE)

    fill_row(ws, 3, 3, WHITE); rh(ws, 3, 7.5)

    for col, txt in enumerate(["Item","Especificación","Detalle Técnico"], 1):
        c(ws, 4, col, txt, bg=NAVY, fc=FC_W, bold=True, sz=10, halign="center")
    rh(ws, 4, 18)

    fill_row(ws, 5, 3, WHITE); rh(ws, 5, 15.8)

    # ── Normativa ─────────────────────────────────────────────────────────
    c(ws, 5, 2, "NORMATIVA APLICABLE", bg=LBLUE, fc=FC_W, bold=True, sz=10)
    c(ws, 5, 1, None, bg=LBLUE); c(ws, 5, 3, None, bg=LBLUE)

    normas = [
        ("ACI 318-19", "Building Code Requirements for Structural Concrete – American Concrete Institute"),
        ("ASCE 7-22",  "Minimum Design Loads and Associated Criteria for Buildings and Other Structures"),
        ("MOPC RD",    "Reglamento para el Análisis y Diseño Sísmico de Estructuras – MOPC Dominican Republic"),
    ]
    for i, (norma, detalle) in enumerate(normas, start=6):
        bg = LGRAY if i % 2 == 0 else WHITE
        c(ws, i, 1, None,   bg=bg)
        c(ws, i, 2, norma,  bg=bg, fc=FC_B, bold=True, sz=10)
        c(ws, i, 3, detalle,bg=bg, fc=FC_B, sz=10, valign="center", wrap=True)
        rh(ws, i, 19.5)

    fill_row(ws, 9, 3, WHITE); rh(ws, 9, 15.8)

    # ── Especificaciones técnicas ──────────────────────────────────────────
    specs = [
        ("1.01", "Control Topográfico",
         "Replanteo mediante brigada topográfica con GPS diferencial y nivel electrónico. Trazado de ejes principales y secundarios. Nivelación de referencia ±0.00. Colocación de estacas y marcadores cada 5.00m a lo largo del perímetro. Registro fotográfico antes y después de cada etapa."),
        ("2.01", "Excavaciones Diversas",
         "Excavación manual en zonas con desnivel mayor a 5cm. Profundidad variable según nivel de proyecto. Paredes verticales con taludes según condición del suelo. Material producto de la excavación a ser retirado en 48 horas máximo. Protección de bordes y señalización de seguridad requerida."),
        ("2.02", "Relleno Granzote",
         "Suministro, regado, nivelado y compactado de granzote granulado 3/4\" limpio, libre de arcillas y materia orgánica. Espesor compactado: 10 cm promedio. Compactación mínima 95% Proctor Estándar. Verificación de niveles con nivel óptico o láser. Material debe cumplir ASTM D422 para granulometría."),
        ("2.03", "Bote Material",
         "Retiro y disposición final del material sobrante de excavación en vertedero municipal autorizado. Camión volteo capacidad mínima 8 M³. Incluye todos los cargos de disposición. Área de trabajo deberá quedar limpia al final de cada jornada."),
        ("3.01", "Acera Hormigón e=0.10m",
         "Hormigón normal f'c=210 Kg/cm² (3,000 PSI), dosificado conforme ACI 211. Resistencia mínima a los 28 días verificada con cilindros (ASTM C39). Malla electrosoldada D2.3 (Ø2.3mm) cuadrícula 15×15cm, colocada en el tercio superior del elemento con separadores a cada 0.50m. Acabado frotado con fratás metálico. Curado mínimo 7 días con membrana de curado (ASTM C309) o agua con arpillera. Juntas de control cada 3.00m máximo. Espesor uniforme: 0.10m."),
        ("3.02", "Badén",
         "Hormigón normal f'c=210 Kg/cm², espesor 0.25m. Malla electrosoldada D2.3 15×15 en zona central y refuerzo adicional en bordes de transición. Acabado frotado en zona peatonal y liso pulido en zona vehicular (centro 1.20m de ancho). Pendiente de drenaje 2% mínimo hacia la calle. Ancho total: 2.00m. Longitud según diseño. Curado mínimo 72h antes de apertura al tráfico vehicular."),
        ("4.01", "Limpieza Continua y Final",
         "Limpieza continua durante toda la obra: retiro diario de escombros, residuos de concreto y materiales sobrantes. Limpieza final: barrido, recolección y bote de toda la basura generada. Lavado a presión de aceras terminadas. Las áreas adyacentes deben quedar en igual o mejor condición que la inicial. Acta de recepción firmada por ambas partes."),
    ]
    heights = [69, 70, 72, 58, 79.5, 79.5, 72]
    for i, ((item, spec, detalle), h) in enumerate(zip(specs, heights), start=10):
        bg = LGRAY if i % 2 == 0 else WHITE
        c(ws, i, 1, item,    bg=bg, fc=FC_B, bold=True, sz=10, halign="center")
        c(ws, i, 2, spec,    bg=bg, fc=FC_B, bold=True, sz=10, valign="top", wrap=True)
        c(ws, i, 3, detalle, bg=bg, fc=FC_B, sz=10, valign="top", wrap=True)
        rh(ws, i, h)

    fill_row(ws, 17, 3, WHITE); rh(ws, 17, 15.8)
    c(ws, 17, 2, "CONDICIONES GENERALES", bg=LBLUE, fc=FC_W, bold=True, sz=10)
    c(ws, 17, 1, None, bg=LBLUE); c(ws, 17, 3, None, bg=LBLUE)

    condiciones = [
        ("Seguridad Laboral",
         "Cumplimiento estricto de Ley 87-01 y reglamentos del Ministerio de Trabajo RD. Equipos de protección personal (EPP) obligatorio: casco, botas, guantes, chaleco reflectivo. Señalización de obra visible y conos de seguridad en todo el perímetro de trabajo."),
        ("Control de Calidad",
         "Ensayos de cilindros de hormigón: mínimo 3 cilindros por cada 10 M³ vaciados. Prueba de asentamiento (slump) en cada vaciada: rango 7.5-10 cm. Verificación de compactación de relleno con densímetro nuclear o cono de arena (mínimo 1 prueba por cada 50 M²)."),
        ("Garantía",
         "12 meses a partir de la firma del Acta de Recepción Final. Reparación de fisuras, desplomes o defectos de acabado sin costo adicional dentro del período de garantía."),
    ]
    cond_heights = [63, 63, 40.5]
    for i, ((cond, det), h) in enumerate(zip(condiciones, cond_heights), start=18):
        bg = LGRAY if i % 2 == 0 else WHITE
        c(ws, i, 1, None,  bg=bg)
        c(ws, i, 2, cond,  bg=bg, fc=FC_B, bold=True, sz=10, valign="top", wrap=True)
        c(ws, i, 3, det,   bg=bg, fc=FC_B, sz=10, valign="top", wrap=True)
        rh(ws, i, h)


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    wb = Workbook()
    wb.remove(wb.active)

    sheet_presupuesto(wb)
    sheet_volumetria(wb)
    sheet_analisis(wb)
    sheet_cronograma(wb)
    sheet_especificaciones(wb)

    nombre = "Presupuesto_Acera_Hotel_Jaragua_Jun2026.xlsx"
    wb.save(nombre)

    print(f"\n✓ Archivo generado: {nombre}")
    print(f"  Hojas: {' | '.join(ws.title for ws in wb.worksheets)}")
    print(f"  Empresa: Lantana Business Corp SRL.  |  Ing. Wilton Díaz – CODIA 20798")
    print(f"  Proyecto: Aceras Perimetral – Hotel Jaragua, Santo Domingo")

if __name__ == "__main__":
    main()
