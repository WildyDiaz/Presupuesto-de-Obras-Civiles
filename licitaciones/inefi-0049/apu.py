"""Análisis de costos unitarios por tipo de partida.

Cada partida del listado se clasifica por su descripción y se arma su
análisis con tres grupos: materiales/equipos (con ITBIS transparentado),
mano de obra (cuadrilla / rendimiento) y herramientas (3 % de la MO).

Componentes:
  ('M', código, cantidad)                 material de la base de precios
  ('E', código, cantidad)                 equipo de la base de precios
  ('X', descripción, unidad, precio, cant) material/suministro específico
  ('O', oficio, jornales)                 mano de obra
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from precios import MATERIALES


@dataclass
class APU:
    componentes: list = field(default_factory=list)
    rendimiento: float = 0.0          # unidades por día de la cuadrilla
    cuadrilla: str = ""
    tipo: str = ""


def mo(rend: float, cuad: dict) -> list:
    return [("O", of, n / rend) for of, n in cuad.items()]


def _cuad_txt(cuad: dict) -> str:
    return " + ".join(f"{n:g} {of}" for of, n in cuad.items())


def _apu(tipo, comps, rend, cuad):
    return APU(comps + mo(rend, cuad), rend, _cuad_txt(cuad), tipo)


C_ALB = {"Albañil": 1, "Ayudante": 1}
C_ALB2 = {"Albañil": 1, "Ayudante": 2}
C_AYU = {"Ayudante": 1}
C_PIN = {"Pintor": 1, "Ayudante": 0.5}
C_ELE = {"Electricista": 1, "Ayudante": 1}
C_PLO = {"Plomero": 1, "Ayudante": 1}
C_SOL = {"Soldador estructurista": 1, "Ayudante": 1}
C_TEC = {"Montador / techador": 1, "Ayudante": 1}
C_TOP = {"Topógrafo": 1, "Cadenero": 2}
C_OPE = {"Operador de equipo": 1, "Ayudante": 1}


# ---------------------------------------------------------------- hormigón
def hormigon(fc="H210", lb_acero=150.0, m2_enc=4.0, ligadora=False, rend_vaciado=5.0,
             tipo="Hormigón armado", vaciado_alto=False):
    comps = []
    if ligadora:
        comps += [("M", "CEM", 9.5), ("M", "ARE", 0.55), ("M", "GRA", 0.78), ("M", "AGU", 50),
                  ("E", "LIGA", 1 / 6)]
    else:
        comps += [("M", fc, 1.05)]
    if lb_acero:
        comps += [("M", "ACE", lb_acero * 1.07), ("M", "ALA", lb_acero * 0.025)]
    if m2_enc:
        comps += [("M", "MAD", m2_enc * 1.4), ("M", "PLY", m2_enc * 0.03), ("M", "CLA", m2_enc * 0.2)]
    comps += [("E", "VIB", 0.08)]
    # mano de obra por componentes (jornales por m³)
    if lb_acero:
        comps += mo(450 / lb_acero, {"Varillero": 1, "Ayudante": 1})
    if m2_enc:
        comps += mo(9 / m2_enc, {"Carpintero": 1, "Ayudante": 1})
    comps += mo(rend_vaciado, {"Albañil": 1, "Ayudante": 3})
    comps += [("O", "Maestro de obra", 0.06)]
    return APU(comps, rend_vaciado, "Varillero + Carpintero + Albañil + Ayudantes", tipo)


def piso_ha(espesor=0.10, malla=True, fc="H210", rend=30.0, terminacion="frotado"):
    comps = [("M", fc, espesor * 1.05)]
    if malla:
        comps += [("M", "MAL", 1.08)]
    comps += [("M", "MAD", 0.6), ("M", "CLA", 0.03), ("E", "VIB", 0.01), ("E", "HELI", 1 / 120),
              ("M", "AGU", 3)]
    return _apu(f"Piso de hormigón ({terminacion})", comps, rend, {"Albañil": 1, "Ayudante": 3})


# ------------------------------------------------------------- mampostería
def bloque(pulg=6, bnp=False, aguayo=False):
    cod = {4: "B4", 6: "B6", 8: "B8"}[pulg]
    relleno = {4: 0.006, 6: 0.010, 8: 0.014}[pulg]
    comps = [("M", cod, 13.1), ("M", "CEM", 0.28), ("M", "ARE", 0.028), ("M", "ACE", 1.6 * 1.07),
             ("M", "AGU", 6)]
    if bnp or aguayo:  # todos los huecos llenos
        comps += [("M", "CEM", relleno * 9.0 * (4 if bnp or aguayo else 1)), ("M", "ARE", relleno * 1.6),
                  ("M", "GRA", relleno * 2.2)]
    else:
        comps += [("M", "CEM", relleno * 3.0), ("M", "ARE", relleno * 0.5), ("M", "GRA", relleno * 0.7)]
    rend = 9.0 if (bnp or aguayo) else 11.0
    if pulg == 8:
        rend -= 1.5
    return _apu("Mampostería de bloques", comps, rend, C_ALB)


def mortero_sup(funda, arena, rend, tipo, cuad=C_ALB):
    return _apu(tipo, [("M", "CEM", funda), ("M", "ARF", arena), ("M", "AGU", 4)], rend, cuad)


def pintura(cod, gal, rend, tipo, base=0.0):
    comps = [("M", cod, gal)]
    if base:
        comps += [("M", "PBAS", base)]
    comps += [("M", "MAS", 0.004), ("E", "ANDA", 0.02)]
    return _apu(tipo, comps, rend, C_PIN)


# ---------------------------------------------------------- tierra y bote
def excavacion(mecanica: bool):
    if mecanica:
        return _apu("Excavación mecánica", [("E", "RETRO", 0.07)], 40, C_AYU)
    return _apu("Excavación a mano", [], 2.8, C_AYU)


def relleno_rep():
    return _apu("Relleno de reposición compactado", [("E", "PLAN", 0.06), ("M", "AGU", 25)], 4.5, C_AYU)


def relleno_mat(cod="CAL", espon=1.30, mecanico=True):
    comps = [("M", cod, espon), ("M", "AGU", 40)]
    if cod in ("CAL", "MIN"):
        comps += [("E", "CAMV", espon / 6)]
    if mecanico:
        comps += [("E", "ROD", 0.018), ("E", "MOTO", 0.010), ("E", "CIST", 0.010)]
        return _apu("Relleno con material compactado", comps, 60, {"Operador de equipo": 0, "Ayudante": 1})
    comps += [("E", "PLAN", 0.07)]
    return _apu("Relleno con material compactado", comps, 4.0, C_AYU)


def bote(carga_mano=False):
    comps = [("E", "CAMV", 1.25 / 6)]
    if carga_mano:
        return _apu("Carga a mano y bote", comps, 4.5, C_AYU)
    comps += [("E", "RETRO", 0.04)]
    return _apu("Carga mecánica y bote", comps, 80, C_AYU)


# ---------------------------------------------------- estructura metálica
def acero_lb(cod="AEST", rend_lb=380.0, tipo="Estructura metálica", grua=0.0006):
    comps = [("M", cod, 1.06), ("M", "ELE", 0.018), ("M", "PANT", 0.0028), ("M", "THN", 0.0008),
             ("E", "SOLD", 1 / rend_lb), ("E", "GRUA", grua)]
    return _apu(tipo, comps, rend_lb, {"Soldador estructurista": 1, "Ayudante": 2})


def tubo_pieza(cod, largo, tipo="Fabricación y montaje de tubos"):
    comps = [("M", cod, largo * 1.03), ("M", "ELE", 0.25 + 0.06 * largo), ("M", "PANT", 0.02 * largo),
             ("E", "SOLD", 0.03 + 0.012 * largo), ("E", "GRUA", 0.01 * largo)]
    rend = max(2.0, 30.0 / (1 + largo))
    return _apu(tipo, comps, rend, C_SOL)


def suministro(desc, und, precio, rend, cuad, tipo="Suministro e instalación", extra=None):
    comps = [("X", desc, und, precio, 1.0)] + (extra or [])
    return _apu(tipo, comps, rend, cuad)


def mat(cod, cant=1.0, rend=20.0, cuad=C_ELE, tipo="Suministro e instalación", extra=None):
    return _apu(tipo, [("M", cod, cant)] + (extra or []), rend, cuad)


def global_pa(desc, monto, tipo="Partida global"):
    """Partida alzada cotizada (sin mano de obra separada)."""
    return APU([("X", desc, "PA", monto, 1.0)], 1.0, "Subcontrato especializado", tipo)


# ------------------------------------------------------------- eléctrico
def salida(luminaria=None, tubo="EMT12", pies=55, caja="CAJO", rend=3.0, extra=None):
    comps = [("M", tubo, 2.2), ("M", "TH12", pies), ("M", caja, 1), ("M", "MISCE", 85)]
    if luminaria:
        comps += [("M", luminaria, 1)]
    comps += extra or []
    return _apu("Salida eléctrica", comps, rend, C_ELE)


def alimentador(pies_por_pie: dict, tubo, tubo_pies=10.0):
    comps = [("M", c, q * 1.05) for c, q in pies_por_pie.items()]
    comps += [("M", tubo, 1.05 / tubo_pies), ("M", "MISCE", 6)]
    return _apu("Alimentador eléctrico", comps, 120, C_ELE)


# ------------------------------------------------------------- sanitario
def tuberia(cod, zanja=0.0, tipo="Tubería"):
    comps = [("M", cod, 3.28 * 1.05), ("M", "ACCP", 0)]
    rend = 30
    if zanja:
        comps += [("M", "ARE", zanja * 0.25)]
        rend = 12
    return _apu(tipo, comps, rend, C_PLO)


def aparato(cod, extra_mat=None, rend=2.0):
    comps = [("M", cod, 1)] + (extra_mat or [("M", "P12", 6), ("M", "D2", 6), ("M", "ACCP", 0)])
    return _apu("Aparato sanitario", comps, rend, C_PLO)


# ----------------------------------------------------- reglas de selección
def _num(rx, s, default):
    m = re.search(rx, s)
    return float(m.group(1)) if m else default


def clasificar(desc: str, und: str, cant: float) -> APU:  # noqa: C901 (tabla de reglas)
    d = desc.lower()
    u = und.lower().replace(".", "").replace(",", "").strip()

    def has(*pal):
        return all(p in d for p in pal)

    # ---- reglas prioritarias
    if "tub" in d and ("sch" in d or "sdr" in d or "pvc" in d) and u in ("ml",):
        zanja = 0.5 if ("excav" in d or "zanja" in d or "interconex" in d) else 0.0
        if "1 -1/2" in d or "1-1/2" in d:
            cod = "P112"
        elif "ø 4" in d or "ø4" in d:
            cod = "D4"
        elif "ø 3\"" in d or "ø3\"" in d:
            cod = "D3"
        elif "ø 2" in d or "ø2" in d:
            cod = "D2"
        elif "1/2" in d:
            cod = "P12"
        elif "3/4" in d:
            cod = "P34"
        else:
            cod = "P1"
        return tuberia(cod, zanja, "Tubería sanitaria" if cod.startswith("D") else "Tubería de agua potable")
    # salidas eléctricas
    if "salida" in d:
        if "iluminación en emt en techo" in d:
            return salida("LEST", "EMT12", 90, "CAJO", 1.5, extra=[("E", "ANDA", 1)])
        if "2x32" in d:
            return salida("LV232")
        if "panel led" in d:
            return salida("LP18")
        if "luminarias en techo" in d:
            return salida(None)
        if "interruptor" in d:
            return salida(None, "EMT12", 40, "CAJ24", 4, extra=[("M", "INT", 1)])
        if "gfci" in d:
            return salida(None, "PVC12E", 50, "CAJ24", 4, extra=[("M", "TCG", 1)])
        if "240" in d or "208" in d:
            return salida(None, "PVC12E", 70, "CAJ24", 3.5, extra=[("M", "TC240", 1), ("M", "TH10", 40)])
        return salida(None, "PVC12E" if "pvc" in d or "tc" in d else "EMT12", 50, "CAJ24", 4,
                      extra=[("M", "TCD", 1)])
    if "alimentador" in d or "acometida desde panel" in d or "enlace entre cuarto" in d:
        if "2thhn#10" in d:
            return alimentador({"TH10": 2, "TH12": 1}, "EMT34")
        if "2thhn#8" in d:
            return alimentador({"TH8": 2, "TH10": 1, "TH12": 1}, "PVC34E")
        if "2c thw # 4" in d or "thw # 4" in d:
            tubo = "PVC2E"
            return alimentador({"THW4": 2, "TH6": 1, "TH8": 1}, tubo, 19 if "1t-pvc" in d else 1e9)
        if "acometida desde panel" in d:
            return _apu("Acometida entre paneles", [("M", "TH6", 2 * 80), ("M", "TH8", 80), ("M", "TH10", 80),
                                                    ("M", "EMT1", 8), ("M", "MISCE", 900)], 1, C_ELE)
        if "enlace" in d:
            return _apu("Enlace eléctrico a dugouts", [("M", "TH12", 6 * 2 * 160), ("M", "TH14", 6 * 160),
                                                       ("M", "PVC34E", 16), ("M", "MISCE", 1800)], 0.5, C_ELE)
        return alimentador({"TH10": 2, "TH12": 1}, "PVC34E")
    if d.startswith("bote") or "carga y bote" in d:
        return bote(carga_mano=("mano" in d) or cant < 20)
    if "conexión" in d and ("séptico" in d or "septico" in d):
        return _apu("Conexión sanitaria", [("M", "D4", 20), ("M", "ACCP", 0)], 2, C_PLO)
    if "vertedero" in d:
        return _apu("Vertedero revestido", [("M", "B6", 25), ("M", "CEM", 3), ("M", "ARE", 0.2), ("M", "CERP", 2.5),
                                             ("M", "PEG", 0.4), ("M", "DPI", 1)], 0.8, C_ALB)
    if "ducha" in d:
        return aparato("DUC", [("M", "P12", 12), ("M", "DPI", 1), ("M", "D2", 6), ("M", "ACCP", 0)], 2)
    # ---- preliminares
    if "letrero" in d:
        if "pley" in d:
            return global_pa("Letrero institucional del play (estructura, rotulación e instalación)", 165000)
        return mat("LETR", 1, 1.0, {"Albañil": 1, "Ayudante": 2}, "Letrero de obra",
                   extra=[("M", "CEM", 2), ("M", "MAD", 20)])
    if "caseta" in d:
        return _apu("Caseta de materiales", [("M", "MAD", 420), ("M", "ZINC", 14), ("M", "PLY", 8),
                                             ("M", "CLA", 25), ("M", "CEM", 6), ("M", "ARE", 0.6),
                                             ("M", "GRA", 0.6)], 1 / 4, {"Carpintero": 1, "Ayudante": 2})
    if ("verja de protecci" in d) or ("cierre perimetral provi" in d):
        return _apu("Cierre provisional", [("M", "ZINC", 1.4), ("M", "MAD", 9), ("M", "CLA", 0.4)], 12,
                    {"Carpintero": 1, "Ayudante": 1})
    if "topogr" in d and u == "mes":
        return _apu("Control topográfico", [("E", "TOPO", 22)], 1 / 22, C_TOP)
    if "replanteo" in d or "topografia" in d or "topografía" in d or "demarcacion de las bases" in d:
        if u in ("pa",):
            return _apu("Replanteo", [("E", "TOPO", 1), ("M", "MAD", 20), ("M", "CLA", 2)], 1, C_TOP)
        rend = 150 if u == "ml" else 700
        return _apu("Replanteo y control topográfico", [("E", "TOPO", 1 / rend), ("M", "MAD", 0.04),
                                                        ("M", "CLA", 0.004)], rend, C_TOP)
    if "charrancha" in d:
        return _apu("Charrancha", [("M", "MAD", 3.2), ("M", "CLA", 0.15)], 25, {"Carpintero": 1, "Ayudante": 1})
    if "limpieza" in d and ("final" in d or "periódica" in d or "continua" in d):
        return _apu("Limpieza continua y final", [("E", "CAMV", 6)], 1 / 30, {"Ayudante": 3})
    if "capa vegetal" in d or ("limpieza" in d and "terreno" in d):
        if u.startswith("m³") or u == "m3":
            return _apu("Limpieza y acondicionamiento", [("E", "RETRO", 0.05), ("E", "CAMV", 1.25 / 6)], 60, C_AYU)
        return _apu("Limpieza y corte de capa vegetal", [("E", "RETRO", 0.008), ("E", "CAMV", 0.125 / 6)],
                    500, C_AYU)
    if re.search(r"\btala\b", d):
        return _apu("Tala y bote de árboles", [("E", "MSIE", 0.25), ("E", "CAMV", 0.5)], 4, {"Ayudante": 3})
    if "desmonte de lampara" in d:
        return _apu("Desmonte de lámparas", [("E", "ANDA", 1)], 4, C_ELE)
    if "demoli" in d:
        if "h.a" in d or "torres" in d:
            return _apu("Demolición de elementos de HA", [("E", "COMP", 0.35), ("E", "CAMV", 1.3 / 6),
                                                          ("E", "RETRO", 0.25)], 1.2, {"Albañil": 1, "Ayudante": 3})
        if "pisos" in d or "pavimento" in d:
            return _apu("Demolición de pisos", [("E", "COMP", 0.04), ("E", "CAMV", 0.15 / 6)], 18, {"Ayudante": 2})
        if "dugout" in d:
            return _apu("Demolición de dugouts", [("E", "COMP", 0.05), ("E", "CAMV", 0.25 / 6)], 12, {"Ayudante": 3})
        rend = 20 if u == "ml" else 25
        return _apu("Demolición de muros", [("E", "COMP", 0.02)], rend, {"Ayudante": 2})
    # ---- movimiento de tierra
    if "corte de material" in d:
        return _apu("Corte de material", [("E", "RETRO", 0.035), ("E", "PALA", 0.01)], 200, C_AYU)
    if "transporte interno" in d:
        return _apu("Transporte interno", [("E", "PALA", 0.03), ("E", "CAMV", 0.08)], 120, C_AYU)
    if "transporte, regado" in d and "no clasificado" in d:
        return _apu("Regado y compactado de material", [("E", "CAMV", 0.1), ("E", "MOTO", 0.012),
                                                        ("E", "ROD", 0.015), ("E", "CIST", 0.01)], 150, C_AYU)
    if "material clasificado de mina" in d:
        return relleno_mat("MIN", 1.30)
    if "terminación de superficie" in d or "terminacion de superficie" in d:
        return _apu("Terminación de superficie", [("E", "MOTO", 0.0012), ("E", "ROD", 0.001)], 1200, C_AYU)
    if "arena roja" in d:
        if "suministro" in d:
            return _apu("Suministro de arena roja", [("M", "ARR", 1.05)], 400, C_AYU)
        return _apu("Colocación de arena roja", [("E", "ROD", 0.002), ("M", "AGU", 5)], 180, {"Ayudante": 2})
    if "tierra negra" in d and "grama" not in d and "grma" not in d:
        if "suministro" in d:
            return _apu("Suministro de tierra negra", [("M", "TNE", 1.05)], 400, C_AYU)
        return _apu("Colocación de tierra negra", [("E", "ROD", 0.0015)], 220, {"Ayudante": 2})
    if "grama" in d or "grma" in d:
        comps = [("M", "GRM", 1.03), ("M", "AGU", 10)]
        if "tierra negra" in d:
            comps += [("M", "TNE", 0.10)]
        return _apu("Siembra de grama", comps, 250, {"Jardinero": 1})
    if "arboriz" in d or "arboles de 6" in d:
        return mat("ARB", 1, 6, {"Jardinero": 1, "Ayudante": 1}, "Arborización")
    if "excavaci" in d or d.startswith("excavacion"):
        if "poste" in d:
            return _apu("Excavación para poste", [], 0.5, {"Ayudante": 2})
        mecanica = cant >= 40 and "mano" not in d
        return excavacion(mecanica)
    if "zanja ic" in d:
        return _apu("Zanja eléctrica IC-301", [("M", "ARE", 0.3), ("M", "CEM", 0.5)], 2.5, {"Ayudante": 1})
    if "granzote" in d:
        return relleno_mat("GRZ", 1.25, mecanico=False)
    if "caliche" in d:
        return relleno_mat("CAL", 1.30, mecanico=True)
    if ("relleno" in d) and ("compactado" in d) and ("reposici" not in d):
        return relleno_mat("CAL", 1.30, mecanico=False)
    if u in ("m³", "m3") and d.strip() == "relleno":
        return relleno_mat("CAL", 1.30, mecanico=True)
    if "relleno" in d:
        return relleno_rep()
    if "bote" in d and ("material" in d or "escombro" in d):
        return bote(carga_mano=("mano" in d) or cant < 20)
    if has("arenas", "e=20"):
        return _apu("Filtro de arena", [("M", "ARE", 1.15)], 6, C_AYU)
    if has("gravas", "e=20"):
        return _apu("Filtro de grava", [("M", "GRA", 1.15)], 6, C_AYU)
    if "asiento de arena" in d:
        return _apu("Asiento de arena", [("M", "ARE", 1.15)], 5, C_AYU)

    # ---- hormigón armado (m³)
    if u in ("m³", "m3") or "losa techo (" in d or "viga de amarre 15x20" in d:
        lig = "ligadora" in d or "1:2:4" in d
        fc = "H240" if "240" in d else ("H140" if "140" in d else ("H180" if "180" in d else "H210"))
        if "limpieza" in d:
            return hormigon("H140", 0, 0, rend_vaciado=8, tipo="Hormigón de limpieza")
        if "grout" in d:
            return _apu("Grout de nivelación", [("M", "GROUT", 72)], 0.25, C_ALB)
        if "empotramiento" in d:
            return hormigon(fc, 0, 2, rend_vaciado=3, tipo="Hormigón de empotramiento")
        if "pedestal" in d and "zapata" in d:
            return hormigon(fc, 130, 2.0, rend_vaciado=7, tipo="Zapata de pedestales")
        if "pedestal" in d:
            return hormigon(fc, 220, 6.7, rend_vaciado=3, tipo="Pedestales")
        if "zapata" in d and "colum" in d:
            return hormigon(fc, 175, 3.0, lig, rend_vaciado=5, tipo="Zapata de columnas")
        if "zapata" in d:
            return hormigon(fc, 120, 2.0, lig, rend_vaciado=5, tipo="Zapata de muros")
        if "columna" in d:
            return hormigon(fc, 400, 22, lig, rend_vaciado=2.0, tipo="Columnas", vaciado_alto=False)
        if "viga" in d or "dintel" in d:
            return hormigon(fc, 260, 13, lig, rend_vaciado=2.5, tipo="Vigas y dinteles")
        if "losa" in d or "piso en hormig" in d:
            alto = "techo" in d or "asiento" in d
            return hormigon(fc, 105, 9 if alto else 3, lig, rend_vaciado=5, tipo="Losas de hormigón armado",
                            vaciado_alto=alto and not lig)
    if "losa de piso" in d:
        return piso_ha(0.10, True, "H210", 30, "losa de piso")
    if "tapa de ha" in d:
        return _apu("Tapa de hormigón armado", [("M", "CEM", 1.2), ("M", "ARE", 0.07), ("M", "GRA", 0.1),
                                                 ("M", "ACE", 8), ("M", "MAD", 6)], 2, C_ALB)

    # ---- pisos y áreas exteriores (m²)
    if "superficie sintética" in d or "superficie sintetica" in d:
        return suministro("Superficie deportiva sintética suspendida (losetas modulares) instalada", "m²",
                          2350.0, 120, C_ALB, "Superficie deportiva")
    if "piso sint" in d:
        area = 608.0
        return global_pa(f"Piso deportivo sintético para cancha ({area:.0f} m²), suministro e instalación",
                         area * 2350.0, "Piso deportivo sintético")
    if "chapapote" in d:
        return piso_ha(0.08, True, "H180", 30, "chapapote")
    if "rampa" in d or "rastrillado" in d:
        return piso_ha(0.10, True, "H210", 22, "rastrillado")
    if u in ("m2", "m²") and ("piso" in d or "pisos" in d or "plaza" in d or "aceras" in d or d.strip() == "de hormigon") and \
            ("hormig" in d or "ha " in d or "ha e" in d or "malla" in d or "aceras" in d):
        esp = 0.12 if "0.12" in d else 0.10
        return piso_ha(esp, ("malla" in d) or ("pisos ha" in d), "H210", 30, "frotado")
    if "terminacion de piso en area de juegos" in d:
        return _apu("Terminación de piso (pulido y nivelación)", [("M", "CEM", 0.12), ("E", "HELI", 1 / 150)],
                    60, C_ALB)
    if "granito" in d and "meseta" not in d:
        return _apu("Piso de granito", [("M", "GRAN", 1.05), ("M", "CEM", 0.25), ("M", "ARE", 0.03),
                                        ("M", "LEC", 0.3)], 9, {"Ceramista": 1, "Ayudante": 1})
    if "meseta" in d:
        return _apu("Meseta de granito", [("M", "MESG", 1.0), ("M", "CEM", 0.3), ("M", "ACE", 6)], 1.5,
                    {"Ceramista": 1, "Ayudante": 1})
    if "cerámica" in d or "ceramica" in d or "losetas" in d:
        cod = "CERP" if "pared" in d else "CERS"
        return _apu("Revestimiento cerámico", [("M", cod, 1.08), ("M", "PEG", 0.12), ("M", "LEC", 0.35)], 8,
                    {"Ceramista": 1, "Ayudante": 1})

    # ---- mampostería
    if "pañete" in d:
        pass
    elif ("bloque" in d or "block" in d) or ("muro" in d and u in ("m²", "m2") and "pañete" not in d
                                           and "pintura" not in d and "demol" not in d):
        pulg = 8 if ("8" in d and "0.8" not in d) else (4 if "0.10" in d else 6)
        if "0.2 " in d or "0.2 con" in d:
            pulg = 8
        bnp = ("bnp" in d or "dnp" in d or "b.n.p" in d)
        return bloque(pulg, bnp, "aguayo" in d or "hoyos llenos" in d)
    if "antepecho" in d:
        return bloque(6, False, False)

    # ---- terminaciones
    if "fraguache" in d:
        return mortero_sup(0.05, 0.004, 45, "Fraguache")
    if "pañete" in d:
        if "pulido" in d or "púlido" in d:
            return mortero_sup(0.24, 0.022, 11, "Pañete pulido")
        if "techo" in d:
            return mortero_sup(0.20, 0.022, 10, "Pañete en techo")
        return mortero_sup(0.18, 0.022, 14, "Pañete")
    if "fino" in d:
        return mortero_sup(0.32, 0.035, 16, "Fino de techo")
    if "cantos" in d:
        return mortero_sup(0.02, 0.002, 30, "Cantos")
    if "mocheta" in d:
        return mortero_sup(0.04, 0.004, 25, "Mochetas")
    if "zabaleta" in d:
        return mortero_sup(0.05, 0.005, 25, "Zabaletas")
    if "impermeabilizante" in d:
        return mat("IMP", 1, 3, C_ALB, "Impermeabilizante integral")
    if "escalones" in d:
        return _apu("Escalones de hormigón", [("M", "H210", 0.06), ("M", "ACE", 5), ("M", "MAD", 1.5),
                                                          ("M", "CLA", 0.1)], 6, C_ALB)
    if d.strip() == "escalera":
        return _apu("Escalera de hormigón armado", [("M", "H210", 1.6), ("M", "ACE", 180), ("M", "MAD", 60),
                                                    ("M", "PLY", 3), ("M", "CLA", 6)], 0.33,
                    {"Albañil": 1, "Carpintero": 1, "Varillero": 1, "Ayudante": 3})

    # ---- pintura
    if "pintura" in d or "pinturas" in d:
        if "demarcac" in d or "lineas" in d:
            return pintura("PTRA", 0.10, 10, "Demarcación de líneas")
        if "cancha" in d or (u in ("m2", "m²") and d.strip() == "pintura"):
            return pintura("PDEP", 0.09, 45, "Pintura deportiva acrílica", base=0.03)
        if "verja" in d:
            return pintura("PACR", 0.06, 35, "Pintura acrílica en verja")
        if "base" in d:
            return pintura("PBAS", 0.035, 45, "Pintura base")
        return pintura("PACR", 0.062, 30, "Pintura acrílica (2 manos)")

    # ---- estructura metálica de techados
    if u == "lb":
        if "riostra" in d or "tirante" in d:
            return acero_lb("VARR", 300, "Riostras / tirantes")
        if "correa" in d:
            return acero_lb("AGAL", 420, "Correas")
        if "conexiones" in d:
            return acero_lb("PERN", 250, "Conexiones y pernos")
        if "placa" in d:
            return acero_lb("AEST", 280, "Placas de acero")
        return acero_lb("AEST", 380, "Cerchas y columnas metálicas", grua=0.0009)
    if "tillas" in d:
        if u.startswith("pl"):
            return _apu("Tillas Ø1/2\"", [("M", "VAR12", 0.668 * 1.05), ("M", "ELE", 0.01)], 120, C_SOL)
        return _apu("Tillas Ø1/2\" x 1.40 m", [("M", "VAR12", 0.668 * 4.6 * 1.05), ("M", "ELE", 0.03)], 40, C_SOL)
    if d.startswith("pl 0.40"):
        return _apu("Placa base 0.40x0.40x3/4\"", [("M", "PL34", 34.0), ("M", "ELE", 0.4)], 6, C_SOL)
    if d.startswith("pernos"):
        return _apu("Pernos de anclaje", [("M", "PERN34", 1)], 24, C_SOL)
    if d.startswith("tuercas"):
        return _apu("Tuercas y arandelas", [("M", "TUE34", 1)], 60, C_SOL)
    if "grouting" in d:
        return _apu("Grouting de placas", [("M", "GROUT", 1.2)], 6, C_ALB)
    if "cartabones" in d:
        return _apu("Cartabones", [("M", "PL38", 1.8), ("M", "ELE", 0.1)], 24, C_SOL)
    m = re.search(r"tubos de ø\s*([\d\-/]+)\"\s*(?:sch-40|stw)\s*x\s*([\d.]+)\s*m", d)
    if m:
        diam = m.group(1)
        largo = float(m.group(2))
        cod = {"1-1/2": "TB15", "2": "TB2", "2-1/2": "TB25", "3": "TB3", "10": "TB10"}[diam]
        return tubo_pieza(cod, largo)
    if "monten" in d or "montén" in d:
        return _apu("Correas montén galvanizado", [("M", "MONT", 1.04), ("M", "TORA", 0.3), ("M", "ELE", 0.003),
                                                   ("E", "GRUA", 0.0006)], 220, C_TEC)
    if "casquillo" in d:
        return _apu("Casquillos de correa", [("M", "PL14", 5.2), ("M", "ELE", 0.08)], 30, C_SOL)
    if "aluzinc" in d and "canaleta" not in d:
        return _apu("Cubierta de aluzinc", [("M", "ALUZ", 1.12), ("M", "TORA", 6)], 45, C_TEC)
    if "translucid" in d:
        return _apu("Planchas traslúcidas", [("M", "TRAS", 1), ("M", "TORA", 8)], 20, C_TEC)
    if "canaleta" in d:
        if "drenaje pluvial de piso" in d:
            return _apu("Canaleta pluvial de piso con rejilla", [("M", "H210", 0.06), ("M", "ACE", 4),
                                                                   ("M", "REJ", 3.28), ("M", "MAD", 2)], 6, C_ALB)
        if "metálica" in d or "metalica" in d:
            return _apu("Canaleta metálica 0.20x0.20", [("M", "PL14", 0.0), ("X", "Canaleta en lámina galvanizada cal. 22 0.20x0.20", "pl", 255.0, 1.04),
                                                        ("M", "ELE", 0.005)], 80, C_TEC)
        return _apu("Canaleta aluzinc", [("M", "CANA", 1.04), ("M", "TORA", 1.5)], 90, C_TEC)
    if "bajante" in d:
        if u.startswith("pl"):
            return _apu("Bajante pluvial PVC Ø3\"", [("M", "D3", 1.05), ("M", "ACCP", 0)], 80, C_PLO)
        return _apu("Bajante pluvial PVC Ø6\" de 7 m", [("M", "D6", 7 * 3.28 * 1.05), ("M", "ACCP", 0)], 4, C_PLO)

    # ---- equipamiento deportivo
    if "hidraulico" in d or "hidráulico" in d:
        return mat("TABH", 1, 0.5, {"Montador / techador": 1, "Ayudante": 2}, "Estructura de baloncesto")
    if "tablero" in d and "breaker" not in d:
        cod = "TABV" if "vidrio" in d else "TABF"
        return mat(cod, 1, 0.5, {"Montador / techador": 1, "Ayudante": 2}, "Tablero de baloncesto",
                   extra=[("M", "H210", 0.8), ("M", "ACE", 40)])
    if "parales" in d:
        return mat("PARV", 1, 1, C_ALB, "Parales de voleibol", extra=[("M", "CEM", 3)])
    if "malla de vol" in d:
        return mat("MALV", 1, 4, C_AYU, "Malla de voleibol")
    if "poste linea de foul" in d:
        return mat("FOUL", 1, 0.5, {"Soldador estructurista": 1, "Ayudante": 2}, "Poste de foul",
                   extra=[("M", "H210", 0.5), ("M", "ACE", 30)])
    if "banquetas" in d:
        return global_pa("Fabricación y suministro de banquetas metálicas para dugouts (2 uds)", 145000)

    # ---- verjas, puertas, carpintería
    if "malla cicl" in d or "malla ciclonica" in d:
        if "porto" in d or "puerta" in d:
            return _apu("Portón de malla ciclónica", [("M", "MALC", 2.5), ("M", "THG2", 4.5), ("M", "ELE", 0.3),
                                                      ("M", "PANT", 0.1)], 2, C_SOL)
        alto = 2.4 if "dugout" in d else 2.0
        if "antepcho" in d or "antepecho" in d:
            alto = 6.0
        comps = [("M", "MALC", alto * 1.05), ("M", "THG114", 1.4 + alto / 3), ("M", "ALA", 0.3)]
        if "verja" in d:
            comps += [("M", "THG2", 0.4)]
        if "trinchera" in d:
            comps += [("X", "Alambre de púas / trinchera", "ml", 45.0, 3.0)]
        comps += [("M", "CEM", 0.3), ("M", "ARE", 0.02), ("M", "GRA", 0.03)]
        return _apu("Verja de malla ciclónica", comps, 10 if alto < 3 else 6, C_SOL)
    if "puerta tubo hg" in d:
        return global_pa("Puerta de tubo HG Ø2\" con malla ciclónica 6.00x2.60 m (fabricación e instalación)", 98000)
    if "porton" in d or "portón" in d:
        return _apu("Portón metálico", [("X", "Portón metálico de tubo y malla (m²)", "m²", 5200.0, 1.0)], 4, C_SOL)
    if "everdoor" in d:
        return mat("PUEV", 1, 1, {"Carpintero": 1, "Ayudante": 1}, "Puerta metálica")
    if "puerta pvc" in d:
        return mat("PUEP", 1, 2, {"Carpintero": 1, "Ayudante": 1}, "Puerta PVC")
    if "salomónicas" in d or "salomonicas" in d:
        return mat("VENT", 12, 3, {"Carpintero": 1, "Ayudante": 1}, "Ventana salomónica")
    if "barandas" in d:
        return _apu("Barandas y pasamanos", [("M", "THG2", 2.6), ("M", "ELE", 0.2), ("M", "PANT", 0.04),
                                             ("M", "PESM", 0.03)], 6, C_SOL)
    if "louvers laterales" in d:
        return global_pa("Louver lateral en L 5.80x2.48x0.85 m (fabricación, pintura e instalación)", 78500)
    if "louvers frontales" in d:
        return global_pa("Louver frontal en L 0.98x0.84 m (fabricación, pintura e instalación)", 14800)
    if "pantalla" in d:
        return global_pa("Pantalla de lámina de acero perforada según detalle (fabricación e instalación)", 165000)
    if "monolito" in d:
        return global_pa("Monolito de señalización según detalle (estructura, revestimiento y rotulación)", 92000)

    # ---- obras sanitarias especiales
    if "cámara séptica" in d or "camara septica" in d:
        return global_pa("Cámara séptica 1.70x3.40x1.70 m completa (excavación, HA, mampostería, tapas)", 168000)
    if d.strip() == "filtrante":
        return global_pa("Pozo filtrante completo (perforación, encamisado y conexión)", 72000)
    if "cisterna de 4,000" in d:
        return global_pa("Cisterna 4,000 gl 2.50x3.50x2.00 m completa con bomba y tanque", 465000)
    if "cámaras de inspecci" in d or "camaras de inspecci" in d or "caja de inspecci" in d:
        return _apu("Cámara de inspección", [("M", "B6", 30), ("M", "CEM", 4), ("M", "ARE", 0.35), ("M", "GRA", 0.15),
                                             ("M", "ACE", 12), ("M", "MAD", 6)], 1.0, C_ALB)
    if "desag" in d:
        return aparato("DPI", [("M", "D2", 6), ("M", "ACCP", 0)], 6)
    if "ventilación" in d or "ventilacion" in d:
        return _apu("Ventilación sanitaria Ø3\"", [("M", "D3", 12), ("M", "ACCP", 0)], 4, C_PLO)
    if "válvula" in d or "valvula" in d:
        return aparato("VAL112" if "1 1/2" in d else "VAL34", [("M", "ACCP", 0)], 8)
    if "inodoro" in d and "dispensador" not in d:
        return aparato("INO")
    if "lavamanos" in d:
        return aparato("LAV" if "empotrable" in d else "LAVS")
    if "orinal" in d or "urinal" in d:
        return aparato("ORI")
    if "espejo" in d:
        return aparato("ESP", [], 6)
    if "dispensador de jab" in d:
        return aparato("DJAB", [], 8)
    if "dispensador papel" in d:
        return aparato("DPAP", [], 8)
    if "porta toalla" in d:
        return aparato("DTOA", [], 8)
    if "papelera" in d:
        return aparato("PAPE", [], 10)
    if "accesorios (dispensador" in d:
        return _apu("Accesorios de baño", [("M", "DTOA", 1), ("M", "DPAP", 1), ("M", "DJAB", 1)], 3, C_PLO)
    if "bomba p/cisterna" in d:
        return aparato("BOMB5", [("M", "ACCP", 0)], 1)
    if "tanque de 132" in d:
        return aparato("TQ132", [("M", "ACCP", 0)], 1)
    if "piezas e inst. bomba" in d:
        return _apu("Piezas e instalación de bomba", [("X", "Piezas, válvulas y accesorios de equipo de bombeo", "ud", 18500.0, 1)],
                    0.5, C_PLO)
    if "tapa de cisterna" in d:
        return aparato("TAPAG", [("M", "CEM", 0.5)], 4)
    if "desague pluvial" in d:
        return aparato("DPI", [("M", "D2", 6)], 6)
    if "aspersor" in d:
        return aparato("ASP", [("M", "P112", 3), ("M", "ACCP", 0)], 6)

    # ---- eléctrico: media tensión y acometidas
    if "diseño de planos" in d:
        return global_pa("Diseño de planos eléctricos y tramitación ante la EDE", 95000)
    if "transformador" in d:
        return mat("TRAF", 1, 0.5, {"Electricista": 2, "Ayudante": 2}, "Transformador",
                   extra=[("E", "GRUA", 3)])
    if "poste hav" in d:
        return mat("POST", 1, 0.5, {"Electricista": 1, "Ayudante": 3}, "Poste", extra=[("E", "GRUA", 3)])
    if re.search(r"estructura (pr|mt|ss)", d):
        return mat("ESTR", 1, 1, {"Electricista": 1, "Ayudante": 1}, "Estructura de media tensión")
    if "cable aaac" in d:
        return mat("AAAC2", 1.05, 300, C_ELE, "Cable de media tensión")
    if "alambre urd" in d:
        return mat("URD2", 1.05, 200, C_ELE, "Cable URD")
    if "cono de alivio" in d:
        return mat("CONO", 1, 2, C_ELE)
    if "elbow" in d:
        return mat("ELBO", 1, 2, C_ELE)
    if "soporte 1ø" in d:
        return suministro("Soporte para terminal de cable aislado", "ud", 3200.0, 4, C_ELE)
    if "materiales menores" in d or "materiales misceláneos" in d:
        return global_pa("Materiales menores y misceláneos eléctricos", 35000 if "menores" in d else 18000)
    if "tubería imc" in d or "tuberia imc" in d:
        return mat("IMC2", 1, 10, C_ELE)
    if "tubería pvc de 2" in d or "tuberia pvc de 2" in d:
        return mat("PVC2E", 1, 12, C_ELE)
    if "liquid tight" in d:
        return suministro("Tubería liquid tight 2\"", "pl", 310.0, 60, C_ELE)
    m = re.match(r"(curva pvc|condulect|coupling imc|conector recto|adaptador hembra|tuerca bushing|conector curvo lt|"
                 r"conector recto lt|conector hub|abrazadera unitrust|terminal de ojo|cinta de aviso|barra chanel|"
                 r"tornillos \+tarugos)", d)
    if m:
        precios_acc = {"curva pvc": 360, "condulect": 1850, "coupling imc": 620, "conector recto": 480,
                       "adaptador hembra": 210, "tuerca bushing": 95, "conector curvo lt": 1450,
                       "conector recto lt": 980, "conector hub": 1350, "abrazadera unitrust": 125,
                       "terminal de ojo": 340, "cinta de aviso": 1650, "barra chanel": 1450,
                       "tornillos +tarugos": 2800}
        k = m.group(1)
        return suministro(desc, und, float(precios_acc[k]), 20, C_ELE, "Accesorio eléctrico")
    if "base medidor" in d or "portamedidor" in d:
        return mat("BMED", 1, 2, C_ELE)
    if "varilla para aterrizaje" in d:
        return mat("VTIE", 1, 6, C_ELE)
    if "sistema de aterrizaje" in d:
        return _apu("Sistema de puesta a tierra", [("M", "VTIE", 3), ("M", "TH6", 40), ("M", "MISCE", 1500)], 1, C_ELE)
    if "registro" in d:
        if "hormig" in d:
            return mat("REGH", 1, 1, C_ALB)
        if "4*4" in d:
            return suministro("Registro 4x4x2 con tapa", "ud", 165.0, 16, C_ELE)
        return mat("REGM", 1, 6, C_ELE)
    if "panel" in d and "breaker" in d:
        if "16/32" in d:
            return mat("PB1632", 1, 1, C_ELE)
        if "4-8" in d:
            return mat("PB48", 1, 1.5, C_ELE, extra=[("M", "BR1", 4)])
        if "8-16" in d:
            return mat("PB816", 1, 1.5, C_ELE)
        return mat("PB1224", 1, 1, C_ELE, extra=[("M", "BR1", 8), ("M", "BR2", 2)])
    if "push button" in d:
        return mat("CONT", 1, 1, C_ELE)
    if d.startswith("s/ breaker 20/2"):
        return mat("BR2", 1, 12, C_ELE)
    if d.startswith("s/ breaker"):
        return mat("BR1", 1, 16, C_ELE)
    if "luminarias led tipo estadio" in d:
        return mat("LEST", 1, 3, C_ELE, extra=[("E", "ANDA", 1), ("E", "GRUA", 0.5)])
    if "cobra" in d:
        return mat("LCOB", 1, 2, C_ELE, extra=[("E", "ANDA", 1)])
    if "luminaria tipo estanca" in d:
        return mat("LEST2", 1, 6, C_ELE)
    if "panel led circular" in d:
        return mat("LP24", 1, 8, C_ELE)
    if "mano de obra" in d:
        return APU([("O", "Electricista", 40), ("O", "Ayudante", 40)], 1 / 40, "1 Electricista + 1 Ayudante",
                   "Mano de obra eléctrica")
    # suministros "S/" del techado
    sup = [
        ("varilla de tierra", "VTIE", 4), ("cadena de eslabones", "CHAIN", 150), ("tubo emt 1\"", "EMT1", 12),
        ("tubo emt 1/2", "EMT12", 16), ("alambre thhn # 12", "TH12", 600), ("alambre thhn # 8", "TH8", 500),
        ("alambre de goma", "G123", 400), ("caja octagonal", "CAJO", 16), ("caja 2*4", "CAJ24", 16),
        ("roseta", "ROS", 20), ("bombillo", "BOMBI", 40), ("interruptor simple", "INT", 12),
        ("toma corriente", "TCD", 12),
    ]
    for clave, cod, rend in sup:
        if clave in d:
            return mat(cod, 1.0, rend, C_ELE, "Suministro e instalación eléctrica")
    acc = {"curva emt 1\"": 145, "curva emt 1/2": 65, "copling emt 1\"": 58, "copling emt 1/2": 22,
           "conector recto 1\"": 62, "conector recto 1/2": 24, "barra unitup": 520, "expansión": 28, "tape": 195}
    for clave, precio in acc.items():
        if clave in d:
            return suministro(desc, und, float(precio), 40, C_ELE, "Accesorio eléctrico")

    raise KeyError(f"Partida sin regla de análisis: {desc!r} [{und}]")


def descripcion_material(codigo: str) -> tuple[str, str, float]:
    return MATERIALES[codigo]
