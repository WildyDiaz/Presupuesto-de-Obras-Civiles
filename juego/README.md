# 🏗️ Constructora RD — Simulador de Obra

Juego de gestión de construcción ambientado en la República Dominicana, en la
misma línea temática que el PWA de presupuestos de obras civiles. Diriges una
constructora: tomas contratos, compras materiales a precios de mercado,
contratas cuadrillas y llevas cada obra por sus fases reales hasta entregarla.

## Cómo jugar

Abre `juego/index.html` en cualquier navegador (no necesita servidor ni
dependencias). El progreso se guarda solo en el navegador (`localStorage`).

### Objetivo
Hacer crecer el capital de la constructora entregando obras a tiempo sin quebrar.

### Mecánicas
- **Contratos**: cada obra paga un monto fijo con un **anticipo del 40%** al
  firmar y el saldo al entregar. Tiene un **plazo**; si te atrasas, hay
  penalización por día.
- **Almacén**: compras 5 materiales reales (cemento, varilla, block, arena,
  grava) cuyos **precios fluctúan cada día**. Compra en baja para ahorrar.
- **Cuadrilla**: contratas maestros, albañiles y ayudantes. Cada uno cobra
  jornal diario. **Sin maestro la cuadrilla rinde −35%**; cada maestro acelera
  el avance.
- **Fases de obra** (orden real): replanteo y movimiento de tierra →
  cimentación → estructura → mampostería → losa/techo → instalaciones →
  terminación. Cada fase consume materiales específicos y requiere mano de obra.
- **Avanzar día**: la cuadrilla trabaja, consume material y cobra jornal.
  Pueden ocurrir **eventos**: lluvia, alza de precios, inspecciones, bonos.

### Consejos
- No mantengas cuadrilla grande sin obra activa: pagas jornales en balde.
- Compra el material justo a tiempo para cada fase y aprovecha las bajas de
  precio.
- Entrega a tiempo para ganar reputación; los atrasos cuestan dinero y prestigio.

## Detalles técnicos
Un solo archivo HTML autónomo (HTML + CSS + JavaScript vanilla), sin librerías
externas. Misma paleta y tipografía que el PWA `PresupuestoObra RD`.
