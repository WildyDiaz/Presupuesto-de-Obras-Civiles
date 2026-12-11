# Oferta económica INEFI-CCC-CP-2026-0049

Generador del Sobre B (y del cronograma del Sobre A) para los 6 lotes del proceso
INEFI-CCC-CP-2026-0049, con el mismo formato de las ofertas anteriores de LANTANAS
(DIE-CCC-LPN-2026-0004).

## Uso

```bash
# los listados .xls de la institución se convierten antes a .xlsx
soffice --headless --convert-to xlsx --outdir listados *.xls
python lotes.py --listados listados --plantilla-f033 SNCC_F033_Of_Economica.docx \
    --salida "2_ARCHIVOS GENERADOS" --firma firma_sello.png --logo logo_inefi.jpeg
```

La imagen de firma y sello y el logo no están en el repositorio: se pasan por parámetro.

## Archivos

| Módulo | Qué hace |
|---|---|
| `listado.py` | Lee los listados de cantidades de la institución (partidas, capítulos, indirectos, filas). |
| `precios.py` | Precios base de materiales, equipos y jornales (ConstruCosto Santo Domingo, nov-2026). |
| `apu.py` | Clasifica cada partida y arma su análisis de costos unitarios. |
| `generar.py` | Catálogo de insumos y preparación de las partidas (lo usa `oferta.py`). |
| `oferta.py` | Calibra al 98.6 % del lote y escribe la oferta y los análisis en formato DIE. |
| `cronograma.py` | Programa con recursos nivelados; Excel de cronograma/rendimientos y XML de MS Project. |
| `flujo.py` | Flujograma de caja mensual con anticipo, amortización y retenciones. |
| `f033.py` | Llena el formulario oficial SNCC.F.033. |
| `firma_hf.py`, `pdf_firma.py` | Firma y sello en el pie de página del Excel y en cada página del PDF. |
| `lotes.py` | Corre todo para los lotes indicados y deja el comparativo de control interno. |
