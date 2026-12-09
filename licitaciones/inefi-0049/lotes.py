"""Genera el Sobre B completo (y el cronograma del Sobre A) de los lotes indicados.

Uso:
  python lotes.py --listados DIR --plantilla-f033 F033.docx --salida DIR \
      [--firma firma.png] [--logo logo.jpg] [--lotes 1,2,3] [--sin-pdf]

DIR de listados debe contener los .xlsx de la institución (los .xls se convierten antes
con LibreOffice: soffice --headless --convert-to xlsx).
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys

import openpyxl
from openpyxl.styles import Font

import cronograma
import f033
import flujo
import pdf_firma

LOTES = {
    "1": ("LISTADO DE CANTIDADES LICEO CIENTIFICO DR MIGUEL CANELA LAZARO.xlsx",
          "Liceo Científico Dr. Miguel Canela Lázaro", "Salcedo – Villa Tapia, Hermanas Mirabal", 35_000_000, 24),
    "2": ("LISTADO DE CANTIDADES ESCUELA BASICA BATEY CENTRAL.xlsx",
          "Escuela Básica Batey Central", "La Romana", 35_000_000, 24),
    "3": ("LISTADO DE CANTIDADES ESCUELA MARIA NICOLASA BILLINI.xlsx",
          "Escuela María Nicolasa Billini", "Los Llanos, San Pedro de Macorís", 18_400_000, 16),
    "4": ("LISTADO DE CANTIDADES LICEO JUNCALITO ABAJO.xlsx",
          "Liceo Juncalito Abajo", "Jánico, Santiago", 18_400_000, 16),
    "5": ("LISTADO DE CANTIDADES PLEY CENTRO EDUCATIVO SAN JOSE FE Y ALEGRIA.xlsx",
          "Play Centro Educativo San José Fe y Alegría", "Pantoja, Santo Domingo Oeste", 25_000_000, 20),
    "6": ("LISTADO DE CANTIDADES LICEO CAPOTILLO.xlsx",
          "Liceo Capotillo", "Capotillo, Santo Domingo", 9_000_000, 16),
}
OBJETIVO = 0.986
AQUI = os.path.dirname(os.path.abspath(__file__))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--listados", required=True)
    ap.add_argument("--plantilla-f033", required=True)
    ap.add_argument("--salida", required=True)
    ap.add_argument("--firma")
    ap.add_argument("--logo")
    ap.add_argument("--lotes", default=",".join(LOTES))
    ap.add_argument("--sin-pdf", action="store_true")
    ap.add_argument("--trabajo", default="/tmp/inefi_calculo", help="carpeta para los datos intermedios (.json)")
    a = ap.parse_args()
    ctrl_dir = os.path.join(a.salida, "3_CONTROL INTERNO (NO ENTREGAR)")
    os.makedirs(ctrl_dir, exist_ok=True)
    resumen = []
    for lote in a.lotes.split(","):
        arch, centro, ubic, ref, semanas = LOTES[lote]
        os.makedirs(a.trabajo, exist_ok=True)
        js = os.path.join(a.trabajo, f"lote{lote}.json")
        cmd = [sys.executable, os.path.join(AQUI, "oferta.py"), os.path.join(a.listados, arch), "--lote", lote,
               "--centro", centro, "--ubicacion", ubic, "--referencia", str(ref), "--objetivo", str(OBJETIVO),
               "--salida", a.salida, "--json", js]
        if a.firma:
            cmd += ["--firma", a.firma]
        if a.logo:
            cmd += ["--logo", a.logo]
        print(subprocess.run(cmd, check=True, capture_output=True, text=True).stdout.strip())
        d = json.load(open(js, encoding="utf-8"))
        cr = cronograma.libro(d, semanas, a.salida, a.firma)
        fc = flujo.libro(d, cr, a.salida, a.firma)
        fo = f033.llenar(a.plantilla_f033, d, os.path.join(
            a.salida, "7_FORMULARIO OFERTA ECONOMICA (SNCC.F.033)",
            f"LOTE {lote} - FORMULARIO DE OFERTA ECONOMICA (SNCC.F.033) LANTANAS.docx"))
        d["cronograma"] = {k: v for k, v in cr.items() if k != "rendimientos"}
        d["rendimientos"] = cr["rendimientos"]
        d["semanas"] = semanas
        with open(js, "w", encoding="utf-8") as fh:
            json.dump(d, fh, ensure_ascii=False, indent=1)
        if not a.sin_pdf:
            for x in (d["rutas"]["oferta"], d["rutas"]["analisis"], fc, cr["xlsx"]):
                pdf_firma.convertir(x, a.firma)
            pdf_firma.convertir(fo, a.firma, expediente="INEFI-CCC-CP-2026-0049")
            tabla_rendimientos_pdf(cr["xlsx"], lote, a.firma)
            # el PDF del cronograma lleva el nombre de DIE
            base = os.path.dirname(cr["xlsx"])
            os.replace(os.path.splitext(cr["xlsx"])[0] + ".pdf",
                       os.path.join(base, f"LOTE {lote} - CRONOGRAMA ESQUEMATICO DE EJECUCION LANTANAS.pdf"))
        resumen.append(d)
        print(f"  lote {lote}: {cr['dias']} días, fin {cr['fin']}, flujo y F.033 listos")
    control(resumen, os.path.join(ctrl_dir, "COMPARATIVO OFERTA vs REFERENCIA INEFI - LOTES (USO INTERNO).xlsx"))


def tabla_rendimientos_pdf(xlsx, lote, firma):
    wb = openpyxl.load_workbook(xlsx)
    for ws in list(wb.worksheets):
        if ws.title != "Tabla de rendimientos":
            wb.remove(ws)
    base = os.path.dirname(xlsx)
    tmp = os.path.join(base, f"LOTE {lote} - TABLA DE RENDIMIENTOS LANTANAS.xlsx")
    wb.save(tmp)
    import firma_hf
    if firma:
        firma_hf.insertar(tmp, firma)
    pdf_firma.convertir(tmp, firma)
    os.remove(tmp)


def control(datos, ruta):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RESUMEN"
    ws.append(["USO INTERNO – NO ENTREGAR"])
    ws.append([])
    hdr = ["Lote", "Centro", "Presupuesto INEFI", "Total ofertado", "% de la referencia", "Mínimo sin indicio de temeridad (98 %)",
           "Total a precios de mercado (ConstruCosto nov-2026)", "Diferencia oferta – costo de mercado",
           "Ajuste aplicado a materiales y equipos", "Ajuste aplicado a la mano de obra", "Plazo supuesto (semanas)",
           "Duración programada (días)"]
    ws.append(hdr)
    for d in datos:
        ws.append([int(d["lote"]), d["centro"], d["referencia"], d["total"], d["total"] / d["referencia"],
                   d["referencia"] * 0.98, d["total_precios_base"], d["total"] - d["total_precios_base"], d["fm"], d["fmo"],
                   d["semanas"], d["cronograma"]["dias"]])
    for c in ws[3]:
        c.font = Font(bold=True)
    for row in ws.iter_rows(min_row=4):
        for c in row[2:8]:
            c.number_format = "#,##0.00"
        row[4].number_format = row[8].number_format = row[9].number_format = "0.00%"
    for i, w in enumerate([6, 42, 16, 16, 10, 18, 20, 20, 14, 14, 10, 10], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    for d in datos:
        s = wb.create_sheet(f"LOTE {d['lote']}")
        s.append(["Ítem", "Descripción", "Ud.", "Cantidad", "P.U. ofertado", "Valor", "Tipo de análisis", "Duración (días)"])
        dur = {r["item"] + r["descripcion"]: r["duracion"] for r in d["rendimientos"]}
        for p in d["partidas"]:
            s.append([p["item"], p["descripcion"], p["unidad"], p["cantidad"], p["pu"], round(p["cantidad"] * p["pu"], 2),
                      p["tipo"], dur.get(p["item"] + p["descripcion"])])
        s.column_dimensions["B"].width = 60
        s.column_dimensions["G"].width = 30
    wb.save(ruta)


if __name__ == "__main__":
    main()
