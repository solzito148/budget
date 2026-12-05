# 10 — Bitácora de indicaciones de Sol

Todo lo que Sol indica se anota acá con fecha y se pasa a las reglas correspondientes. **Leer siempre antes de trabajar.**

## 2026-11-24

- **Regla madre:** una planilla por propiedad (CIUDAD, OHIGGINS, BONORINO, AVA) + una de gastos personales de Sol. Cada gasto es de una propiedad **o** personal de Sol.
- **CIUDAD = casa compartida Sol + Chris + Ramón.** Servicios + Almacén Sol + Almacén Chris se suman por mes y se dividen 50/50. Sol paga casi todos los servicios; Chris rinde a fin de mes.
- **Gastos de Chris:** Chris le pasa sus compras a Sol y **Sol las informa por chat** → todas a `ALMACEN CHRIS` (CIUDAD · `Almacen Detalle` col. Importe Chris). Solo **mes + detalle + importe**, **sin fecha**.
- **Liquidación Chris:** ene–abr se calcula pero no se cobra; AVA no entra (Chris lo paga aparte); OHIGGINS y BONORINO = 100% Sol.
- **Gastos personales de Sol** salen de resúmenes (MP, TC MP, BBVA) y de compras en los mails.
- **Ante la duda** (¿personal o propiedad? ¿qué propiedad?) → **preguntar a Sol por pantalla** con tabla; no cargar por descarte.
- **Servicios: importe todos los meses.** Mes vacío = faltante a resolver.
- **Expensas:** se pagan por **transferencia desde Mercado Pago**; el respaldo es el **mail enviado** al administrador con el comprobante adjunto (De Filippo = CIUDAD, Kalmus = OHIGGINS, pereyragladys = BONORINO).
- **Metrogas de OHIGGINS** = la factura a nombre de **INVALMAR / INVILMAR** (cliente 10139236800).
- **Edesur = luz de BONORINO** (cliente 3932799). BONORINO también: ABL partida 1084069 y Metrogas 30010713734.
- **Sol no sube archivos a mano.** Claude guarda todo en Drive. Como el conector no puede sobrescribir los xlsx viejos de la raíz, las planillas vigentes están en la carpeta **`03_Finanzas_y_Gastos`** (ids en `CIUDAD/_inbox/drive_excel_canonico.json`).
- **Nunca pisar el Drive con una versión vieja:** antes de editar, bajar lo último del Drive y combinar (el 24/11 a las 00:25 se perdieron datos de OHIGGINS/BONORINO por eso; se reconstruyeron desde Rendiciones/Control + Gmail).
- **Consolidado por propiedad / mes / tipo de gasto:** `python3 tools/consolidar_2026.py` → `CONSOLIDADO/Consolidado_2026.xlsx` (hojas Consolidado, Faltantes, Liquidación Chris).
- **`GASTOS2026` (Google Sheet) es la planilla de CIUDAD hecha por Sol**; su solapa **`Detalle 2026`** es la que dice los gastos de **almacén** (columnas Importe Sol / Importe Chris).
- **Chris octubre 2026 = $335.669 en 26 gastos** (confirmado por Sol, coincide con `Almacen Detalle`). Los gastos de Chris rondan ~$360.000/mes: el $1.201.880 NO son gastos de Chris sino el saldo calculado de la liquidación → revisar qué entra como almacén compartido (pendiente de definición con Sol).
- **Almacén Chris 2026 confirmado (ramas GitHub + Rendiciones):** may $176.932 (80.000 + 96.932; el 80.000 primero se cargó en agosto y Sol lo corrigió a mayo) · jun $101.000 · jul $155.800 · ago **$0 (confirmado por Sol 24/11)** · sep $237.104 (24 ítems) · oct $335.669 (26 ítems). La columna Chris de `GASTOS2026 › Detalle 2026` NO coincide (oct $403.110 vs $335.669 confirmado por Sol) → no usarla como fuente de Chris sin confirmar.
- Rendición histórica: `CIUDAD/Rendicion_CIUDAD_2026.xlsx` + `build_rendicion_ciudad.py` (rama, 11/09) quedaron reemplazados por `Rendiciones_2026.xlsx`.
- **Ciclo mensual (24/11):** nunca borrar meses anteriores; siempre agregar; todos los meses con todos los valores; armar la **rendición de CIUDAD todos los meses**. Procedimiento completo en `11_ciclo_mensual.md`. Control automático: `tools/verificar_no_borrado.py` (vigente vs nuevo) antes de guardar.
- **Luz OHIGGINS (Edenor Chagas):** mes de la matriz = **mes de emisión de la factura** (criterio original de la planilla; no correr meses ya cargados).
- **Almacén Chris 2026 confirmado por Sol (24/11):** ene–abr $0 · may $176.932 · jun $101.000 · jul $155.800 · ago $0 · sep $237.104 (24) · oct $335.669 (26).
- **Gmail → registro (24/11):** Sol pidió extraer de Gmail pagos, compras y facturas de cada mes y guardarlos → `REGISTROS/registro_gmail_2026.csv` (Drive `03_Finanzas_y_Gastos`). Gas CIUDAD julio: factura $73.694,19 (vto 05/08) cobrada por BBVA en agosto junto con la siguiente → no es faltante.
- **Chris agosto 2026 = $80.000** (Sol, 24/11). Se agregó como fila nueva en `Almacen Detalle`; mayo se mantiene en $176.932 salvo que Sol indique lo contrario.
- **El Patio de los Duendes / Kiosko Duendes = siempre COMIDA de Gastos Personales Sol** (24/11). Movidos mar ($1.930 + $17.049) y oct ($2.300) desde Almacén; agregado oct $23.000.
- Sol pide **todo completo**: cada mes con todos los servicios, almacenes y personales cargados.
- **AVA cuota 14 (diciembre):** $6.818.814, vence 04/12/2026 (Sancor: "Cuota Ava Palpa - Bs As - 202 Y Cochera/S 49"). Cargada PENDIENTE; al pagarla: MEP del vencimiento, matriz diciembre y 50% Sol a Gasto Personal Sol.
- **Regla AVA → calendario (24/11):** cada vez que Sol pasa una cuota de AVA, crear en su Google Calendar un evento de día completo el día de vencimiento: "Pagar cuota AVA Palpa N° X — $monto", con monto, 50/50, cómo pagar y recordatorios 2 días antes y el mismo día. Cuota 14 creada (04/12/2026).
- **Chris mayo 2026 = $176.932** confirmado (24/11), además de agosto $80.000.
- **AVA — dólar (24/11):** la cuota se valúa en USD con el **dólar MEP vendedor del día anterior al vencimiento** (argentinadatos, dólar bolsa). El MEP del día del vencimiento queda como referencia en la columna "criterio anterior".
- **AVA — índices (24/11):** el índice se publica en una fecha y después se calcula la cuota. Por eso la cuota del mes M usa el **último índice publicado: el del mes M-2** (IPC del INDEC sale a mediados del mes siguiente; CAC/CAMARCO alrededor del día 20 del mes siguiente). Verificado con las 14 cuotas: **la cuota sube exactamente lo que subió el CAC de M-2** (diferencia ±0,05 pp). Única excepción: oct-26 subió 4,48% vs CAC ago 4,0% → +0,48 pp, coincide con la rectificación del CAC de junio (2,9% → 3,3%) publicada el 22/09.
- **Al terminar cada tarea, darle siempre a Sol el link de la planilla actualizada en Drive** (carpeta `03_Finanzas_y_Gastos` + link de cada archivo que cambió; ids en `CIUDAD/_inbox/drive_excel_canonico.json › vigente.files`).
- **Barrido Gmail 2026 completo (24/11):** 480 registros en `REGISTROS/gmail_detalle_2026.csv` (ene–nov). Convenciones: Gmail anota el mes de la liquidación/emisión; las planillas de BONORINO y OHIGGINS expensas van por mes de pago → diferencias de un mes no son faltantes.
- **UNA SOLA CARPETA (24/11):** todo va en `03_Finanzas_y_Gastos` (https://drive.google.com/drive/folders/1fc6P038_VTOXtH_GzZRti1rv_UD14w29). **Nunca crear carpetas nuevas** (genera confusión). Se eliminó `Budget_2026_vigente` y su contenido se movió a la raíz.
- **AVA comprobante de pago:** según el aviso de Sancor (24/11), el comprobante se envía a **bfesta@prevencionart.com.ar** (cuenta de depósito: la del Boleto de Compra-Venta). Cuota 14 dic confirmada por Gmail: $6.818.814, vence 04/12/2026.
- **AVA cuota 14 PAGADA 04/12/2026** (op MP 193385634146) · $6.818.814 · MEP venta 03/12 1662.3 → USD 4102.04 · cuenta destino Fideicomiso Ava Palpa Galicia CBU 0070664920000001784200 · CUIT 30-71839523-9.
- **Listado de cuotas pendientes** = hojas `Cashflow Cuotas BBVA` + `Cashflow Compromisos` (CIUDAD, espejo en SOL). Criterio: cuota vista en un resumen BBVA ya vencido = PAGADO. Actualizado 04/12/2026 con resúmenes hasta vto 11/11 y AVA cuota 14 pagada. Falta sumar cuotas de compras nuevas posteriores a julio (BBVA y TC Mercado Pago) que no están en el cashflow.
- **Bōken (Boken Voreno) y Pandora = gastos personales de Sol** (05/12, confirmado). Compras en cuotas: GPS lleva la cuota del mes (C.01 en el mes de compra) y las siguientes como PROYECTADO; el listado de cuotas pendientes (`Cashflow Cuotas BBVA` / `Cashflow Compromisos`) incluye ahora también la **TC Mercado Pago**.
- **Deducción ARCA personal de casas particulares (Susana) 2026:** hoja `ARCA Deducción 2026` en el Google Sheet `ORIGINAL_Tabla_Susi` (id 173WtFMCAwHJvcDUe4cfqkyeaV-J5-UQbfAqNop4v7bU). Datos de ARCA pasados por Sol (05/12): ene–nov cargados; total ene–nov = obligaciones $390.757,83 + sueldos $5.796.137,55 = **$6.186.895,38**. **Diciembre lo pasa Sol en enero 2027** → completar fila de diciembre.
- **Tope deducción casas particulares 2026 = $6.019.671,36** (ganancia no imponible art. 30 inc. a, PDF oficial ARCA "Deducciones art. 30 – período anual 2026"; jul–dic acumulado $5.585.736,93). Susana ene–nov ya suma $6.186.895,38 → deducible tope completo; diciembre no agrega. Ahorro = tope × alícuota marginal de Sol (5%–35%).
