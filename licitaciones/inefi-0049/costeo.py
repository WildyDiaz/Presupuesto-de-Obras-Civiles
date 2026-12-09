"""Cálculo numérico de los análisis (el Excel replica estas cuentas con fórmulas)."""
from __future__ import annotations

from precios import EQUIPOS, HERRAMIENTAS, ITBIS, MATERIALES, jornal_total


def precio_componente(c) -> float:
    t = c[0]
    if t == "M":
        if c[1] == "ACCP":
            return 0.0
        return MATERIALES[c[1]][2]
    if t == "E":
        return EQUIPOS[c[1]][2]
    if t == "X":
        return c[3]
    if t == "O":
        return jornal_total(c[1])
    raise ValueError(t)


def desglose(apu) -> dict:
    mat = eq = mo = 0.0
    for c in apu.componentes:
        q = c[4] if c[0] == "X" else c[2]
        v = q * precio_componente(c)
        if c[0] in ("M", "X"):
            mat += v
        elif c[0] == "E":
            eq += v
        else:
            mo += v
    # accesorios PVC como 12 % del material de tubería
    if any(c[0] == "M" and c[1] == "ACCP" for c in apu.componentes):
        mat *= 1.12
    itb = (mat + eq) * ITBIS
    her = mo * HERRAMIENTAS
    return {"mat": mat, "eq": eq, "itbis": itb, "mo": mo, "her": her, "total": mat + eq + itb + mo + her}
