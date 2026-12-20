# SOL — gastos personales

La planilla oficial de gastos personales de Sol es la **Google Sheet** en Drive:

- **Gastos Personales SOL 2026**: https://docs.google.com/spreadsheets/d/1H9mRK7mxgzEgDo0GqtQidSTseuAHrXfTBtXydNIR5W8/edit

Se creó el 2026-12-20 a partir de `Gastos_SOL_2026.xlsx` de este repo. Desde ese día
los gastos nuevos se cargan en la Google Sheet, no en el `.xlsx`, que queda como respaldo histórico.

## Dónde cargar

- Gastos personales: pestaña `Gastos Personales` (columna B `Año-Mes` = `AAAA-MM` del mes de pago, H `Estado` = `REAL`).
- Almacén de Sol: pestaña `Almacén Sol`.
- `Resumen` suma por fórmula (`SUMIFS` por `Año-Mes` + `REAL`), así que las filas nuevas actualizan los totales solas.
  La planilla usa `;` como separador de fórmulas.

Regla: cada gasto va en el mes en que se pagó.
