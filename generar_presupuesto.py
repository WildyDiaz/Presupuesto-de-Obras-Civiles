"""
Genera un presupuesto de obra civil completo en Excel (.xlsx)
con datos de ejemplo de una vivienda típica en República Dominicana.

Hojas generadas:
  1. Portada        – información general del proyecto
  2. Resumen        – totales por capítulo con gráfico
  3. Partidas       – desglose detallado por partida
  4. Materiales     – lista de materiales con precios unitarios
  5. Mano de Obra   – cuadrillas y costos
  6. Subcontratistas – trabajos tercerizados
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint
import datetime

# ── Paleta de colores ──────────────────────────────────────────────────────────
GOLD      = "B8963C"
DARK_BG   = "111318"
MID_BG    = "16191F"
LIGHT_BG  = "1C1F27"
WHITE     = "FFFFFF"
LIGHT_TXT = "DDD8CC"
GREEN     = "2D6040"
RED_BG    = "2A1414"

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=11, color=WHITE, italic=False):
    return Font(bold=bold, size=size, color=color, italic=italic, name="Calibri")

def border(style="thin"):
    s = Side(style=style, color="2E3140")
    return Border(left=s, right=s, top=s, bottom=s)

def center(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def right():
    return Alignment(horizontal="right", vertical="center")

def money(ws, cell, value):
    ws[cell] = value
    ws[cell].number_format = '#,##0.00'

# ── Datos del proyecto ─────────────────────────────────────────────────────────
PROYECTO = {
    "nombre":    "Construcción Residencia Unifamiliar Tipo B",
    "propietario": "Ing. Carlos Martínez Peña",
    "ubicacion": "Los Jardines del Norte, Santiago, RD",
    "area_m2":   180,
    "fecha":     datetime.date.today().strftime("%d/%m/%Y"),
    "moneda_local": "DOP",
    "tasa_usd":  57.5,
}

CAPITULOS = [
    {
        "id": "01", "nombre": "Preliminares",
        "partidas": [
            {"cod": "01.01", "desc": "Limpieza y chapeo del terreno",            "und": "m²",  "cant": 250,  "pu": 85,    "mat_pct": 0.10},
            {"cod": "01.02", "desc": "Replanteo y nivelación",                   "und": "m²",  "cant": 180,  "pu": 120,   "mat_pct": 0.15},
            {"cod": "01.03", "desc": "Instalación de cerco provisional",         "und": "ml",  "cant": 60,   "pu": 350,   "mat_pct": 0.55},
        ]
    },
    {
        "id": "02", "nombre": "Cimentación",
        "partidas": [
            {"cod": "02.01", "desc": "Excavación de zapatas y vigas",            "und": "m³",  "cant": 42,   "pu": 650,   "mat_pct": 0.05},
            {"cod": "02.02", "desc": "Relleno compactado con material selecto",  "und": "m³",  "cant": 18,   "pu": 800,   "mat_pct": 0.65},
            {"cod": "02.03", "desc": "Hormigón para zapatas f'c=210 kg/cm²",     "und": "m³",  "cant": 14.5, "pu": 8500,  "mat_pct": 0.70},
            {"cod": "02.04", "desc": "Acero de refuerzo zapatas Ø5/8\"",         "und": "kg",  "cant": 1850, "pu": 95,    "mat_pct": 0.80},
            {"cod": "02.05", "desc": "Vigas de cimentación con encofrado",       "und": "ml",  "cant": 85,   "pu": 1200,  "mat_pct": 0.65},
        ]
    },
    {
        "id": "03", "nombre": "Estructura",
        "partidas": [
            {"cod": "03.01", "desc": "Columnas de hormigón armado 30×30",        "und": "m³",  "cant": 8.2,  "pu": 12000, "mat_pct": 0.72},
            {"cod": "03.02", "desc": "Vigas principales y secundarias",          "und": "m³",  "cant": 11.5, "pu": 11500, "mat_pct": 0.72},
            {"cod": "03.03", "desc": "Losa maciza e=12cm f'c=210 kg/cm²",       "und": "m²",  "cant": 180,  "pu": 2800,  "mat_pct": 0.68},
            {"cod": "03.04", "desc": "Escalera de hormigón armado",              "und": "gl",  "cant": 1,    "pu": 95000, "mat_pct": 0.70},
        ]
    },
    {
        "id": "04", "nombre": "Mampostería",
        "partidas": [
            {"cod": "04.01", "desc": "Bloque de hormigón 20×20×40 exterior",     "und": "m²",  "cant": 210,  "pu": 750,   "mat_pct": 0.60},
            {"cod": "04.02", "desc": "Bloque de hormigón 15×20×40 interior",     "und": "m²",  "cant": 155,  "pu": 650,   "mat_pct": 0.58},
            {"cod": "04.03", "desc": "Repello fino paredes exteriores",          "und": "m²",  "cant": 210,  "pu": 420,   "mat_pct": 0.50},
            {"cod": "04.04", "desc": "Repello fino paredes interiores",          "und": "m²",  "cant": 310,  "pu": 380,   "mat_pct": 0.45},
        ]
    },
    {
        "id": "05", "nombre": "Techumbre",
        "partidas": [
            {"cod": "05.01", "desc": "Estructura metálica para techo (zinc)",    "und": "m²",  "cant": 200,  "pu": 1800,  "mat_pct": 0.75},
            {"cod": "05.02", "desc": "Cubierta de zinc galvanizado Cal. 26",     "und": "m²",  "cant": 200,  "pu": 650,   "mat_pct": 0.80},
            {"cod": "05.03", "desc": "Fascia y alero acabado",                   "und": "ml",  "cant": 55,   "pu": 880,   "mat_pct": 0.60},
        ]
    },
    {
        "id": "06", "nombre": "Pisos y Revestimientos",
        "partidas": [
            {"cod": "06.01", "desc": "Contrapiso de hormigón e=10cm",            "und": "m²",  "cant": 180,  "pu": 620,   "mat_pct": 0.65},
            {"cod": "06.02", "desc": "Cerámica 60×60 áreas sociales",            "und": "m²",  "cant": 110,  "pu": 950,   "mat_pct": 0.70},
            {"cod": "06.03", "desc": "Porcelanato 60×60 habitaciones",           "und": "m²",  "cant": 70,   "pu": 1400,  "mat_pct": 0.72},
            {"cod": "06.04", "desc": "Cerámica antideslizante baños",            "und": "m²",  "cant": 25,   "pu": 1100,  "mat_pct": 0.68},
            {"cod": "06.05", "desc": "Revestimiento azulejo baños (pared)",      "und": "m²",  "cant": 55,   "pu": 900,   "mat_pct": 0.68},
        ]
    },
    {
        "id": "07", "nombre": "Instalaciones Sanitarias",
        "partidas": [
            {"cod": "07.01", "desc": "Tuberías PVC agua fría",                   "und": "gl",  "cant": 1,    "pu": 45000, "mat_pct": 0.65},
            {"cod": "07.02", "desc": "Tuberías PVC desagüe y ventilación",       "und": "gl",  "cant": 1,    "pu": 38000, "mat_pct": 0.60},
            {"cod": "07.03", "desc": "Aparatos sanitarios (3 baños completos)",  "und": "gl",  "cant": 1,    "pu": 85000, "mat_pct": 0.80},
            {"cod": "07.04", "desc": "Cisterna 5,000 lts + bomba",               "und": "gl",  "cant": 1,    "pu": 55000, "mat_pct": 0.75},
        ]
    },
    {
        "id": "08", "nombre": "Instalaciones Eléctricas",
        "partidas": [
            {"cod": "08.01", "desc": "Canalización, cajas y breakers",           "und": "gl",  "cant": 1,    "pu": 35000, "mat_pct": 0.60},
            {"cod": "08.02", "desc": "Cableado eléctrico completo",              "und": "gl",  "cant": 1,    "pu": 28000, "mat_pct": 0.70},
            {"cod": "08.03", "desc": "Tomacorrientes, interruptores y placas",   "und": "gl",  "cant": 1,    "pu": 18000, "mat_pct": 0.75},
            {"cod": "08.04", "desc": "Iluminación LED (lámparas y paneles)",     "und": "gl",  "cant": 1,    "pu": 42000, "mat_pct": 0.80},
            {"cod": "08.05", "desc": "Planta eléctrica 10 KVA",                  "und": "gl",  "cant": 1,    "pu": 95000, "mat_pct": 0.90},
        ]
    },
    {
        "id": "09", "nombre": "Carpintería y Acabados",
        "partidas": [
            {"cod": "09.01", "desc": "Puertas interiores de madera (8 und)",     "und": "gl",  "cant": 1,    "pu": 80000, "mat_pct": 0.78},
            {"cod": "09.02", "desc": "Puertas exteriores de hierro forjado",     "und": "gl",  "cant": 1,    "pu": 45000, "mat_pct": 0.75},
            {"cod": "09.03", "desc": "Ventanas de aluminio y cristal",           "und": "m²",  "cant": 35,   "pu": 3800,  "mat_pct": 0.80},
            {"cod": "09.04", "desc": "Cocina integral melamina",                 "und": "gl",  "cant": 1,    "pu": 75000, "mat_pct": 0.85},
            {"cod": "09.05", "desc": "Pintura interior (2 manos)",               "und": "m²",  "cant": 490,  "pu": 220,   "mat_pct": 0.55},
            {"cod": "09.06", "desc": "Pintura exterior impermeabilizante",       "und": "m²",  "cant": 210,  "pu": 350,   "mat_pct": 0.58},
        ]
    },
    {
        "id": "10", "nombre": "Obras Exteriores",
        "partidas": [
            {"cod": "10.01", "desc": "Portón vehicular automático",              "und": "gl",  "cant": 1,    "pu": 65000, "mat_pct": 0.85},
            {"cod": "10.02", "desc": "Verja perimetral de hierro",               "und": "ml",  "cant": 40,   "pu": 3500,  "mat_pct": 0.72},
            {"cod": "10.03", "desc": "Acera y área de estacionamiento",          "und": "m²",  "cant": 55,   "pu": 750,   "mat_pct": 0.60},
            {"cod": "10.04", "desc": "Jardinería y paisajismo",                  "und": "gl",  "cant": 1,    "pu": 25000, "mat_pct": 0.65},
        ]
    },
]

MATERIALES_PRINCIPALES = [
    ("Cemento Portland tipo I (42.5 kg)", "saco",  1,    580,    2200),
    ("Arena de río (m³)",                 "m³",    1,    900,    42),
    ("Piedra picada 3/4\" (m³)",          "m³",    1,    1100,   30),
    ("Block 20×20×40 cm",                "und",   1,    55,     3800),
    ("Block 15×20×40 cm",                "und",   1,    48,     2900),
    ("Varilla Ø5/8\" 9m",                "und",   1,    820,    210),
    ("Varilla Ø1/2\" 9m",                "und",   1,    520,    180),
    ("Varilla Ø3/8\" 9m",                "und",   1,    320,    250),
    ("Alambre de amarre (rollo)",         "rollo", 1,    750,    12),
    ("Zinc galvanizado Cal.26 3x10",      "lám.",  1,    1250,   200),
    ("Cerámica 60×60 (caja=1.44m²)",     "caja",  1,    950,    80),
    ("Porcelanato 60×60 (caja=1.44m²)",  "caja",  1,    1800,   52),
    ("Tubería PVC 4\" (6m)",              "und",   1,    850,    28),
    ("Tubería PVC 3\" (6m)",              "und",   1,    620,    22),
    ("Cable THW 12 AWG (rollo 100m)",     "rollo", 1,    2800,   8),
    ("Cable THW 10 AWG (rollo 100m)",     "rollo", 1,    3800,   6),
    ("Pintura interior látex (gal)",      "gal",   1,    680,    55),
    ("Pintura impermeabilizante (gal)",   "gal",   1,    950,    40),
]

MANO_DE_OBRA = [
    ("Maestro de obras",           "mes",  1, 35000,  6),
    ("Oficial albañil",            "mes",  1, 25000,  8),
    ("Ayudante de albañil",        "mes",  1, 16000, 12),
    ("Plomero oficial",            "mes",  1, 28000,  2),
    ("Electricista oficial",       "mes",  1, 30000,  2),
    ("Carpintero de formaleta",    "mes",  1, 22000,  4),
    ("Herrero / soldador",         "mes",  1, 26000,  2),
    ("Pintor oficial",             "mes",  1, 22000,  1),
    ("Operador de maquinaria",     "día",  1,  4500,  8),
]

SUBCONTRATISTAS = [
    ("Estudio de suelos y topografía",   "gl", 1,  45000),
    ("Diseño estructural y planos",      "gl", 1,  60000),
    ("Impermeabilización losa techo",    "m²", 200, 350),
    ("Instalación A/A (3 equipos)",      "gl", 1, 120000),
    ("Sistema CCTV (6 cámaras)",         "gl", 1,  55000),
    ("Ascensor hidráulico 4 paradas",    "gl", 1, 380000),
    ("Supervisión técnica (% obra)",     "gl", 1,  95000),
]


# ══════════════════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def set_col_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def header_row(ws, row, cols, texts, bg=GOLD, fg=DARK_BG, sz=10):
    for col, text in zip(cols, texts):
        c = ws.cell(row=row, column=col, value=text)
        c.font = Font(bold=True, size=sz, color=fg, name="Calibri")
        c.fill = fill(bg)
        c.alignment = center(wrap=True)
        c.border = border()

def data_cell(ws, row, col, value, bold=False, num_fmt=None, align=None, bg=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=bold, size=10, color=LIGHT_TXT, name="Calibri")
    c.border = border()
    if num_fmt:
        c.number_format = num_fmt
    if align:
        c.alignment = align
    if bg:
        c.fill = fill(bg)
    return c


# ══════════════════════════════════════════════════════════════════════════════
# HOJA 1 – PORTADA
# ══════════════════════════════════════════════════════════════════════════════

def hoja_portada(wb):
    ws = wb.create_sheet("Portada", 0)
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 20

    # Fondo general
    for row in range(1, 40):
        for col in range(1, 12):
            ws.cell(row=row, column=col).fill = fill(DARK_BG)

    # Banda dorada superior
    for col in range(1, 12):
        ws.cell(row=2, column=col).fill = fill(GOLD)
        ws.cell(row=3, column=col).fill = fill(GOLD)

    ws.merge_cells("B2:K3")
    c = ws["B2"]
    c.value = "PRESUPUESTO DE OBRA CIVIL"
    c.font = Font(bold=True, size=20, color=DARK_BG, name="Calibri")
    c.alignment = center()

    # Subtítulo
    ws.merge_cells("B5:K5")
    ws["B5"].value = PROYECTO["nombre"]
    ws["B5"].font = Font(bold=True, size=14, color=GOLD, name="Calibri")
    ws["B5"].alignment = center()

    # Datos del proyecto
    datos = [
        ("Propietario",  PROYECTO["propietario"]),
        ("Ubicación",    PROYECTO["ubicacion"]),
        ("Área total",   f'{PROYECTO["area_m2"]} m²'),
        ("Fecha",        PROYECTO["fecha"]),
        ("Moneda",       f'DOP (RD$)  –  USD $ (TCC: {PROYECTO["tasa_usd"]})'),
    ]

    r = 8
    for label, valor in datos:
        ws.merge_cells(f"B{r}:C{r}")
        ws[f"B{r}"].value = label.upper()
        ws[f"B{r}"].font = Font(bold=True, size=9, color=GOLD, name="Calibri")
        ws[f"B{r}"].alignment = right()

        ws.merge_cells(f"D{r}:K{r}")
        ws[f"D{r}"].value = valor
        ws[f"D{r}"].font = Font(size=11, color=WHITE, name="Calibri")
        ws[f"D{r}"].alignment = Alignment(vertical="center")
        ws[f"D{r}"].border = Border(bottom=Side(style="thin", color="2E3140"))
        r += 2

    # Nota legal
    ws.merge_cells("B30:K33")
    ws["B30"].value = (
        "NOTA: Este presupuesto es referencial. Los precios están expresados en "
        "Pesos Dominicanos (DOP) e incluyen materiales, mano de obra y una utilidad "
        "del 12%. Los precios de materiales están sujetos a variaciones del mercado."
    )
    ws["B30"].font = Font(italic=True, size=9, color="777777", name="Calibri")
    ws["B30"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    set_col_widths(ws, {"A": 3, "B": 14, "C": 14, "D": 30, "E": 12, "F": 12,
                         "G": 12, "H": 12, "I": 12, "J": 12, "K": 8})


# ══════════════════════════════════════════════════════════════════════════════
# HOJA 2 – RESUMEN
# ══════════════════════════════════════════════════════════════════════════════

def hoja_resumen(wb, totales_cap):
    ws = wb.create_sheet("Resumen")
    ws.sheet_view.showGridLines = False

    # Título
    ws.merge_cells("A1:F1")
    ws["A1"].value = "RESUMEN POR CAPÍTULO"
    ws["A1"].font = Font(bold=True, size=14, color=GOLD, name="Calibri")
    ws["A1"].fill = fill(DARK_BG)
    ws["A1"].alignment = center()
    ws.row_dimensions[1].height = 32

    # Encabezados
    headers = ["Cód.", "Capítulo", "Subtotal DOP", "Subtotal USD", "% del Total"]
    header_row(ws, 3, range(1, 6), headers, sz=10)

    tasa = PROYECTO["tasa_usd"]
    gran_total_dop = sum(t for _, t in totales_cap)

    r = 4
    for i, (cap_nombre, total_dop) in enumerate(totales_cap):
        cap_id = CAPITULOS[i]["id"]
        bg = LIGHT_BG if i % 2 == 0 else MID_BG
        data_cell(ws, r, 1, cap_id,       align=center(), bg=bg)
        data_cell(ws, r, 2, cap_nombre,   bg=bg)
        data_cell(ws, r, 3, total_dop,    num_fmt='#,##0.00', align=right(), bg=bg)
        data_cell(ws, r, 4, total_dop/tasa, num_fmt='#,##0.00', align=right(), bg=bg)
        pct = total_dop / gran_total_dop if gran_total_dop else 0
        data_cell(ws, r, 5, pct, num_fmt='0.00%', align=center(), bg=bg)
        ws.row_dimensions[r].height = 18
        r += 1

    # Fila SUBTOTAL
    sub_row = r
    for col in range(1, 6):
        ws.cell(row=sub_row, column=col).fill = fill("1e2130")
        ws.cell(row=sub_row, column=col).border = border()
    ws.cell(row=sub_row, column=2).value = "SUBTOTAL DIRECTO"
    ws.cell(row=sub_row, column=2).font = Font(bold=True, color=GOLD, name="Calibri", size=10)
    ws.cell(row=sub_row, column=3).value = gran_total_dop
    ws.cell(row=sub_row, column=3).number_format = '#,##0.00'
    ws.cell(row=sub_row, column=3).font = Font(bold=True, color=GOLD, name="Calibri", size=10)
    ws.cell(row=sub_row, column=3).alignment = right()
    ws.cell(row=sub_row, column=4).value = gran_total_dop / tasa
    ws.cell(row=sub_row, column=4).number_format = '#,##0.00'
    ws.cell(row=sub_row, column=4).font = Font(bold=True, color=GOLD, name="Calibri", size=10)
    ws.cell(row=sub_row, column=4).alignment = right()
    ws.cell(row=sub_row, column=5).value = 1.0
    ws.cell(row=sub_row, column=5).number_format = '0.00%'
    ws.cell(row=sub_row, column=5).alignment = center()

    r += 1
    imprevistos = gran_total_dop * 0.05
    utilidad    = gran_total_dop * 0.12
    itbis       = utilidad * 0.18
    total_final = gran_total_dop + imprevistos + utilidad + itbis

    filas_extra = [
        ("Imprevistos (5%)",     imprevistos),
        ("Utilidad contratista (12%)", utilidad),
        ("ITBIS sobre utilidad (18%)", itbis),
    ]
    for label, val in filas_extra:
        ws.cell(row=r, column=2).value = label
        ws.cell(row=r, column=2).font = Font(size=10, color=LIGHT_TXT, name="Calibri", italic=True)
        ws.cell(row=r, column=2).fill = fill(MID_BG)
        ws.cell(row=r, column=2).border = border()
        ws.cell(row=r, column=3).value = val
        ws.cell(row=r, column=3).number_format = '#,##0.00'
        ws.cell(row=r, column=3).font = Font(size=10, color=LIGHT_TXT, name="Calibri")
        ws.cell(row=r, column=3).fill = fill(MID_BG)
        ws.cell(row=r, column=3).border = border()
        ws.cell(row=r, column=3).alignment = right()
        ws.cell(row=r, column=4).value = val / tasa
        ws.cell(row=r, column=4).number_format = '#,##0.00'
        ws.cell(row=r, column=4).fill = fill(MID_BG)
        ws.cell(row=r, column=4).border = border()
        ws.cell(row=r, column=4).alignment = right()
        for col in [1, 5]:
            ws.cell(row=r, column=col).fill = fill(MID_BG)
            ws.cell(row=r, column=col).border = border()
        r += 1

    # TOTAL FINAL
    for col in range(1, 6):
        ws.cell(row=r, column=col).fill = fill(GOLD)
        ws.cell(row=r, column=col).border = border()
    ws.cell(row=r, column=2).value = "TOTAL GENERAL"
    ws.cell(row=r, column=2).font = Font(bold=True, size=11, color=DARK_BG, name="Calibri")
    ws.cell(row=r, column=3).value = total_final
    ws.cell(row=r, column=3).number_format = '#,##0.00'
    ws.cell(row=r, column=3).font = Font(bold=True, size=11, color=DARK_BG, name="Calibri")
    ws.cell(row=r, column=3).alignment = right()
    ws.cell(row=r, column=4).value = total_final / tasa
    ws.cell(row=r, column=4).number_format = '#,##0.00'
    ws.cell(row=r, column=4).font = Font(bold=True, size=11, color=DARK_BG, name="Calibri")
    ws.cell(row=r, column=4).alignment = right()

    # ── Gráfico de barras ────────────────────────────────────────────────────
    chart = BarChart()
    chart.type = "col"
    chart.title = "Distribución por Capítulo"
    chart.y_axis.title = "DOP"
    chart.x_axis.title = "Capítulo"
    chart.style = 10
    chart.width = 20
    chart.height = 12

    data_ref = Reference(ws, min_col=3, min_row=3,
                         max_row=3 + len(totales_cap) - 1)
    cats = Reference(ws, min_col=2, min_row=4,
                     max_row=3 + len(totales_cap))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, f"H4")

    set_col_widths(ws, {"A": 5, "B": 34, "C": 18, "D": 16, "E": 12,
                         "F": 4, "G": 4})
    return total_final


# ══════════════════════════════════════════════════════════════════════════════
# HOJA 3 – PARTIDAS
# ══════════════════════════════════════════════════════════════════════════════

def hoja_partidas(wb):
    ws = wb.create_sheet("Partidas")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"

    ws.merge_cells("A1:I1")
    ws["A1"].value = "DESGLOSE DE PARTIDAS"
    ws["A1"].font = Font(bold=True, size=13, color=GOLD, name="Calibri")
    ws["A1"].fill = fill(DARK_BG)
    ws["A1"].alignment = center()
    ws.row_dimensions[1].height = 28

    headers = ["Código", "Descripción", "Und.", "Cantidad",
               "P.U. Mat.", "P.U. M.O.", "P.U. Total",
               "Total DOP", "Total USD"]
    header_row(ws, 3, range(1, 10), headers)

    tasa = PROYECTO["tasa_usd"]
    r = 4
    totales_cap = []

    for cap in CAPITULOS:
        # Fila de capítulo
        ws.merge_cells(f"A{r}:I{r}")
        c = ws.cell(row=r, column=1,
                    value=f"  {cap['id']} — {cap['nombre'].upper()}")
        c.font = Font(bold=True, size=10, color=DARK_BG, name="Calibri")
        c.fill = fill(GOLD)
        c.border = border()
        ws.row_dimensions[r].height = 18
        r += 1

        total_cap = 0
        for p in cap["partidas"]:
            bg = LIGHT_BG if r % 2 == 0 else MID_BG
            pu_total = p["pu"]
            pu_mat   = pu_total * p["mat_pct"]
            pu_mo    = pu_total * (1 - p["mat_pct"])
            total    = p["cant"] * pu_total
            total_cap += total

            data_cell(ws, r, 1, p["cod"],    align=center(), bg=bg)
            data_cell(ws, r, 2, p["desc"],   bg=bg)
            data_cell(ws, r, 3, p["und"],    align=center(), bg=bg)
            data_cell(ws, r, 4, p["cant"],   num_fmt='#,##0.00', align=right(), bg=bg)
            data_cell(ws, r, 5, pu_mat,      num_fmt='#,##0.00', align=right(), bg=bg)
            data_cell(ws, r, 6, pu_mo,       num_fmt='#,##0.00', align=right(), bg=bg)
            data_cell(ws, r, 7, pu_total,    num_fmt='#,##0.00', align=right(), bg=bg)
            data_cell(ws, r, 8, total,       num_fmt='#,##0.00', align=right(), bg=bg)
            data_cell(ws, r, 9, total/tasa,  num_fmt='#,##0.00', align=right(), bg=bg)
            ws.row_dimensions[r].height = 16
            r += 1

        # Subtotal del capítulo
        for col in range(1, 10):
            ws.cell(row=r, column=col).fill = fill("1e2130")
            ws.cell(row=r, column=col).border = border()
        ws.cell(row=r, column=2).value = f"Subtotal {cap['id']}"
        ws.cell(row=r, column=2).font = Font(bold=True, size=10, color=GOLD, name="Calibri")
        ws.cell(row=r, column=8).value = total_cap
        ws.cell(row=r, column=8).number_format = '#,##0.00'
        ws.cell(row=r, column=8).font = Font(bold=True, color=GOLD, name="Calibri")
        ws.cell(row=r, column=8).alignment = right()
        ws.cell(row=r, column=9).value = total_cap / tasa
        ws.cell(row=r, column=9).number_format = '#,##0.00'
        ws.cell(row=r, column=9).font = Font(bold=True, color=GOLD, name="Calibri")
        ws.cell(row=r, column=9).alignment = right()
        ws.row_dimensions[r].height = 18
        r += 1

        totales_cap.append((cap["nombre"], total_cap))

    set_col_widths(ws, {"A": 9, "B": 46, "C": 7, "D": 10,
                         "E": 13, "F": 12, "G": 13, "H": 16, "I": 14})
    return totales_cap


# ══════════════════════════════════════════════════════════════════════════════
# HOJA 4 – MATERIALES
# ══════════════════════════════════════════════════════════════════════════════

def hoja_materiales(wb):
    ws = wb.create_sheet("Materiales")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"

    ws.merge_cells("A1:G1")
    ws["A1"].value = "LISTA DE MATERIALES PRINCIPALES"
    ws["A1"].font = Font(bold=True, size=13, color=GOLD, name="Calibri")
    ws["A1"].fill = fill(DARK_BG)
    ws["A1"].alignment = center()
    ws.row_dimensions[1].height = 28

    headers = ["#", "Material / Insumo", "Unidad", "P.U. (DOP)",
               "Cantidad Est.", "Total DOP", "Total USD"]
    header_row(ws, 3, range(1, 8), headers)

    tasa = PROYECTO["tasa_usd"]
    r = 4
    for i, (mat, und, _, pu, cant) in enumerate(MATERIALES_PRINCIPALES):
        bg = LIGHT_BG if i % 2 == 0 else MID_BG
        total = pu * cant
        data_cell(ws, r, 1, i+1,       align=center(), bg=bg)
        data_cell(ws, r, 2, mat,        bg=bg)
        data_cell(ws, r, 3, und,        align=center(), bg=bg)
        data_cell(ws, r, 4, pu,         num_fmt='#,##0.00', align=right(), bg=bg)
        data_cell(ws, r, 5, cant,       num_fmt='#,##0', align=right(), bg=bg)
        data_cell(ws, r, 6, total,      num_fmt='#,##0.00', align=right(), bg=bg)
        data_cell(ws, r, 7, total/tasa, num_fmt='#,##0.00', align=right(), bg=bg)
        ws.row_dimensions[r].height = 16
        r += 1

    set_col_widths(ws, {"A": 5, "B": 40, "C": 10, "D": 14, "E": 14, "F": 16, "G": 14})


# ══════════════════════════════════════════════════════════════════════════════
# HOJA 5 – MANO DE OBRA
# ══════════════════════════════════════════════════════════════════════════════

def hoja_mano_de_obra(wb):
    ws = wb.create_sheet("Mano de Obra")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:G1")
    ws["A1"].value = "PRESUPUESTO DE MANO DE OBRA"
    ws["A1"].font = Font(bold=True, size=13, color=GOLD, name="Calibri")
    ws["A1"].fill = fill(DARK_BG)
    ws["A1"].alignment = center()
    ws.row_dimensions[1].height = 28

    headers = ["#", "Categoría", "Unidad", "Salario Unitario",
               "Cantidad", "Duración", "Total DOP"]
    header_row(ws, 3, range(1, 8), headers)

    tasa = PROYECTO["tasa_usd"]
    r = 4
    total_mo = 0
    for i, (cat, und, _, sal, qty) in enumerate(MANO_DE_OBRA):
        bg = LIGHT_BG if i % 2 == 0 else MID_BG
        total = sal * qty
        total_mo += total
        data_cell(ws, r, 1, i+1,    align=center(), bg=bg)
        data_cell(ws, r, 2, cat,    bg=bg)
        data_cell(ws, r, 3, und,    align=center(), bg=bg)
        data_cell(ws, r, 4, sal,    num_fmt='#,##0.00', align=right(), bg=bg)
        data_cell(ws, r, 5, qty,    num_fmt='#,##0', align=right(), bg=bg)
        data_cell(ws, r, 6, "—",    align=center(), bg=bg)
        data_cell(ws, r, 7, total,  num_fmt='#,##0.00', align=right(), bg=bg)
        ws.row_dimensions[r].height = 16
        r += 1

    # Total
    for col in range(1, 8):
        ws.cell(row=r, column=col).fill = fill(GOLD)
        ws.cell(row=r, column=col).border = border()
    ws.cell(row=r, column=2).value = "TOTAL MANO DE OBRA"
    ws.cell(row=r, column=2).font = Font(bold=True, color=DARK_BG, name="Calibri", size=11)
    ws.cell(row=r, column=7).value = total_mo
    ws.cell(row=r, column=7).number_format = '#,##0.00'
    ws.cell(row=r, column=7).font = Font(bold=True, color=DARK_BG, name="Calibri", size=11)
    ws.cell(row=r, column=7).alignment = right()

    set_col_widths(ws, {"A": 5, "B": 32, "C": 9, "D": 18, "E": 12, "F": 12, "G": 16})


# ══════════════════════════════════════════════════════════════════════════════
# HOJA 6 – SUBCONTRATISTAS
# ══════════════════════════════════════════════════════════════════════════════

def hoja_subcontratistas(wb):
    ws = wb.create_sheet("Subcontratistas")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:F1")
    ws["A1"].value = "TRABAJOS SUBCONTRATADOS"
    ws["A1"].font = Font(bold=True, size=13, color=GOLD, name="Calibri")
    ws["A1"].fill = fill(DARK_BG)
    ws["A1"].alignment = center()
    ws.row_dimensions[1].height = 28

    headers = ["#", "Descripción del Servicio", "Und.", "Cantidad", "P.U. DOP", "Total DOP"]
    header_row(ws, 3, range(1, 7), headers)

    tasa = PROYECTO["tasa_usd"]
    r = 4
    total_sub = 0
    for i, (desc, und, cant, pu) in enumerate(SUBCONTRATISTAS):
        bg = LIGHT_BG if i % 2 == 0 else MID_BG
        total = cant * pu
        total_sub += total
        data_cell(ws, r, 1, i+1,     align=center(), bg=bg)
        data_cell(ws, r, 2, desc,    bg=bg)
        data_cell(ws, r, 3, und,     align=center(), bg=bg)
        data_cell(ws, r, 4, cant,    num_fmt='#,##0', align=right(), bg=bg)
        data_cell(ws, r, 5, pu,      num_fmt='#,##0.00', align=right(), bg=bg)
        data_cell(ws, r, 6, total,   num_fmt='#,##0.00', align=right(), bg=bg)
        ws.row_dimensions[r].height = 16
        r += 1

    for col in range(1, 7):
        ws.cell(row=r, column=col).fill = fill(GOLD)
        ws.cell(row=r, column=col).border = border()
    ws.cell(row=r, column=2).value = "TOTAL SUBCONTRATISTAS"
    ws.cell(row=r, column=2).font = Font(bold=True, color=DARK_BG, name="Calibri", size=11)
    ws.cell(row=r, column=6).value = total_sub
    ws.cell(row=r, column=6).number_format = '#,##0.00'
    ws.cell(row=r, column=6).font = Font(bold=True, color=DARK_BG, name="Calibri", size=11)
    ws.cell(row=r, column=6).alignment = right()

    set_col_widths(ws, {"A": 5, "B": 42, "C": 7, "D": 12, "E": 16, "F": 16})


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    wb = Workbook()
    # Eliminar hoja por defecto
    wb.remove(wb.active)

    # Crear todas las hojas (Partidas primero para obtener totales)
    hoja_portada(wb)
    totales_cap = hoja_partidas(wb)
    total_final = hoja_resumen(wb, totales_cap)
    hoja_materiales(wb)
    hoja_mano_de_obra(wb)
    hoja_subcontratistas(wb)

    # Reordenar para que Portada y Resumen queden primero
    wb.move_sheet("Portada",    offset=-len(wb.sheetnames)+1)
    wb.move_sheet("Resumen",    offset=-len(wb.sheetnames)+2)

    nombre = "Presupuesto_Obra_Civil_RD.xlsx"
    wb.save(nombre)

    print(f"\n✓ Archivo generado: {nombre}")
    print(f"  Hojas:   Portada | Resumen | Partidas | Materiales | Mano de Obra | Subcontratistas")
    print(f"  Partidas: {sum(len(c['partidas']) for c in CAPITULOS)} ítems en {len(CAPITULOS)} capítulos")
    print(f"  Total general: RD$ {total_final:,.2f}  /  US$ {total_final/PROYECTO['tasa_usd']:,.2f}")


if __name__ == "__main__":
    main()
