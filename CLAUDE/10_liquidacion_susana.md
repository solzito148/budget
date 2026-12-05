# Liquidación de Susana (empleada de casas particulares)

Planilla de liquidación (Google Sheets, `ORIGINAL_Tabla_Susi`):
https://docs.google.com/spreadsheets/d/173WtFMCAwHJvcDUe4cfqkyeaV-J5-UQbfAqNop4v7bU

Ver también [`05_propiedades_utilidades_expensas.md`](05_propiedades_utilidades_expensas.md) para cómo se imputa en CIUDAD (`LIMPIEZA CASA`, col. Y) y las compras de Susana en `Almacen Detalle`.

## Formato de montos

- Solo el valor, sin símbolo de moneda.
- Decimal separado por **punto** (ej. `364854.00`).

## Aguinaldo (SAC)

**Criterio:** mitad del mejor mes del semestre, **sin bonos** (los bonos van en columna separada y se restan).
Se carga como fórmula en la hoja, no como valor fijo, para que se actualice si se corrige el mes base:

```
=(N<fila>-L<fila>)/2
```

donde `N` es el total del mes y `L` la columna de bonos.

| Semestre | Mes base | Fórmula | Monto | Dónde / cuándo |
|----------|----------|---------|-------|----------------|
| 1° 2026 (ene-jun) | — | `=(N7-L7)/2` | — | Criterio de junio (mismo método) |
| 2° 2026 (jul-dic) | Octubre ($729.708) | `=(N55-L55)/2` | **$364.854** | Columna SAC, fila de la semana del 18/12; pago 19/12/2026 |

## Deducción ARCA (Ganancias)

Se revisó cuánto se puede deducir ante ARCA por el personal de casas particulares (sueldo + aportes/contribuciones pagados). Antes de cada presentación, verificar en la web de ARCA los topes vigentes del período, porque cambian.

## Control mensual de bonos

Todos los meses (día 1, 8:47 hora de Buenos Aires) corre una tarea programada que revisa si ARCA / Capital Humano / Boletín Oficial / CNTCP dispusieron bonos o sumas no remunerativas para empleadas domésticas. El control **no escribe en la planilla**: solo informa y propone el monto y la fila.

## Reglas generales

- Mostrar los cambios antes de escribir en la planilla.
- Los bonos siempre en su columna propia, separados del sueldo.
