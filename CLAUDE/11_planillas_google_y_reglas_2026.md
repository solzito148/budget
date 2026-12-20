# Planillas oficiales (Google Sheets) y reglas confirmadas por Sol — dic 2026

Las planillas oficiales son las **Google Sheets** de Drive, una por propiedad. Los `.xlsx` del repo son históricos: no se suben ni se usan como fuente de verdad.

| Planilla | ID | Uso |
|---|---|---|
| GASTOS2026 (pestaña `2026`) | `1vNBlSYLr9E2cEoalTHVesTxQfJUEFZSK-sjR8Au_VBU` | CIUDAD: un valor por rubro y mes (F..Q = ene..dic) |
| Gastos O'Higgins | `1ZdHjTroxSxZw_HLbdenNCUoEipbSQaifg0aoGYdNxjI` | Una fila por factura |
| Gastos_BONORINO_2026 | `14398lhBiIOkSAXSbwTp_XTF4M_HmlpTCWkWFCfJIrto` | Matriz `2026` + `Detalle` |
| AVA Cuotas | `1YFRTE_4GpLNnsXLo4ZfNEB_mjg6X1AOofJjobsY6GO8` | Cuotas Sancor |
| Tabla Susi | `173WtFMCAwHJvcDUe4cfqkyeaV-J5-UQbfAqNop4v7bU` | Limpieza CIUDAD (semanal) |
| Gastos Personales SOL 2026 | `1H9mRK7mxgzEgDo0GqtQidSTseuAHrXfTBtXydNIR5W8` | Gastos personales y Almacén Sol |

La planilla v2 de CIUDAD (`Gastos_Ciudad_de_la_Paz_1132_(v2)`) ya no se usa (se conserva, no se borra).

## Reglas (Sol, 19–20/12/2026)

1. **Mes de pago**: todo gasto se rinde en el mes en que se pagó, no en el mes de liquidación/período. Aplica a todas las propiedades.
   - Excepción: Telecentro, gas y luz de CIUDAD van una factura por su propio mes.
2. **Comprobante manda**: si la planilla difiere de un comprobante, se reemplaza por el valor del comprobante.
3. **ABL por partida, nunca por monto**: `3016365` O'Higgins · `1084069` Bonorino · `3977389` CIUDAD (BBVA `CIUDADABL 0070039773890`). Partida desconocida → no cargar, preguntar.
4. **Almacén en GASTOS2026**: se carga a mano en la pestaña `2026` o como detalle en `almacen_2026` con fórmula. Nunca pisar valores a mano con totales del detalle.
   - Nov 2026 = 579.257 y dic = 639.234: totales de Almacén Sol del triage de Mercado Pago (aprobado por Sol).
5. **Spotify** es gasto de CIUDAD, en su propia fila (fila 12, antes "Amazon Prime"), no dentro de Plataformas.
6. **Personal (telco)** = WiFi de O'Higgins.
7. **Ruffitos** = alimento de Ramón → Almacén Sol. **Mariela Rosatelli** = manicura (ASYA NAILS) → personal. **Las Margaritas**, **Somosfeed** → personal. **Verona San Isidro** → ropa personal. **Humus** → Almacén Sol.

## Triage Mercado Pago nov–dic 2026

Archivo: `CIUDAD/_inbox/triage_mp_2026_nov_dic.csv`. Columnas: fecha, comercio, monto_ars, monto_usd, clasificacion, estado, nota. Contiene el detalle renglón por renglón del 28/10 al 19/12/2026.

- **Almacén Sol** → GASTOS2026 fila 13, y detalle en la pestaña `Almacén Sol` de la planilla personal.
- **Personal Sol** → pestaña `Gastos Personales` de la planilla personal.
  - Columna B (`Año-Mes`) es texto `2026-MM`. Al escribir por API, va con apóstrofo; si no, Sheets la convierte en fecha y los SUMIFS del Resumen la ignoran.
  - En la planilla personal, Shell, Farmacity y cafeterías van en `Almacén Sol` (taxonomía de esa hoja). No entran en la fila 13 de GASTOS2026, que es solo comida.
- **"A confirmar"** = no se cargó en ninguna planilla hasta que Sol responda.
