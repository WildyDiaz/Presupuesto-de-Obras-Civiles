"""Lectura de los listados de cantidades publicados por la institución.

Los tres formatos del proceso comparten las columnas:
ítem | descripción | cantidad | unidad. Las filas sin cantidad son capítulos.
Al terminar las partidas vienen los gastos indirectos con su porcentaje.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field


@dataclass
class Fila:
    tipo: str               # 'capitulo' | 'partida'
    item: str
    descripcion: str
    cantidad: float = 0.0
    unidad: str = ""
    fila: int = 0           # fila de la hoja de origen (1 = primera)


@dataclass
class Indirecto:
    nombre: str
    porcentaje: float | None   # fracción (0.10) o None si es monto fijo
    monto: float | None = None
    fila: int = 0


@dataclass
class Listado:
    archivo: str
    filas: list[Fila] = field(default_factory=list)
    indirectos: list[Indirecto] = field(default_factory=list)
    fila_subtotal: int = 0

    @property
    def partidas(self) -> list[Fila]:
        return [f for f in self.filas if f.tipo == "partida"]


def _fmt_item(valor, formato: str) -> str:
    if valor is None or valor == "":
        return ""
    if isinstance(valor, str):
        return valor.strip()
    m = re.search(r"0\.(0+)", formato or "")
    dec = len(m.group(1)) if m else None
    if dec is None:
        txt = f"{valor:.3f}".rstrip("0").rstrip(".")
        if "." not in txt and float(valor) == int(valor):
            txt = str(int(valor))
        return txt
    return f"{valor:.{dec}f}"


def _celdas(path: str):
    """Devuelve filas de tuplas (valor, formato) para xls y xlsx."""
    if path.lower().endswith(".xlsx"):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.worksheets[0]
        for row in ws.iter_rows(max_col=9):
            yield [(c.value, c.number_format) for c in row]
    else:
        import xlrd
        wb = xlrd.open_workbook(path, formatting_info=True)
        ws = wb.sheet_by_index(0)
        for r in range(ws.nrows):
            out = []
            for c in range(min(ws.ncols, 9)):
                cell = ws.cell(r, c)
                xf = wb.xf_list[cell.xf_index]
                fmt = wb.format_map[xf.format_key].format_str
                v = cell.value
                if cell.ctype in (0, 6):
                    v = None
                out.append((v, fmt))
            yield out


def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        try:
            return float(s)
        except ValueError:
            return None
    return None


def leer(path: str) -> Listado:
    lst = Listado(archivo=path)
    en_indirectos = False
    encabezado = False
    for nfila, row in enumerate(_celdas(path), start=1):
        row = row + [(None, "")] * (9 - len(row))
        vals = [v for v, _ in row]
        textos = " ".join(str(v) for v in vals if v not in (None, "")).upper()
        if not encabezado:
            if re.match(r"^(NO\.?|ÍTEM|ITEM)$", str(vals[0] or "").strip().upper()):
                encabezado = True
            continue
        if "SUB" in textos and "TOTAL" in textos and not en_indirectos:
            en_indirectos = True
            lst.fila_subtotal = nfila
            continue
        if en_indirectos:
            nombre = vals[1]
            if not isinstance(nombre, str) or not nombre.strip():
                continue
            n = nombre.strip()
            if re.search(r"TOTAL|COSTOS INDIRECTOS:|GASTOS GENERALES$|GASTOS INDIRECTOS$", n.upper()):
                continue
            pct = _num(vals[2])
            monto = None
            for v in vals[3:7]:
                x = _num(v)
                if x and x > 1000:
                    monto = x
            if monto is not None:
                lst.indirectos.append(Indirecto(n, None, monto, nfila))
            elif pct is not None and pct < 1:
                lst.indirectos.append(Indirecto(n, pct, None, nfila))
            elif re.search(r"PROBETAS|CALIDAD", n.upper()):
                lst.indirectos.append(Indirecto(n, None, 0.0, nfila))
            continue
        item = _fmt_item(vals[0], row[0][1])
        desc = vals[1]
        if not isinstance(desc, str) or not desc.strip():
            continue
        desc = re.sub(r"\s+", " ", desc).strip()
        cant = _num(vals[2])
        und = vals[3]
        if cant is not None and isinstance(und, str) and und.strip():
            lst.filas.append(Fila("partida", item, desc, cant, und.strip(), nfila))
        else:
            lst.filas.append(Fila("capitulo", item, desc, fila=nfila))
    return lst
