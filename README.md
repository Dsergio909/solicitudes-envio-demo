**Proyecto independiente para un usuario real. Esta es una copia de muestra con datos ficticios: no contiene nada del sistema en uso.**

> [Read in English](#english-version)

# Sistema de solicitudes de envío (copia de muestra)

Repositorio demostrativo de un flujo operativo que conecta **Microsoft Forms**, **Excel en línea** (con fórmulas clásicas que se recalculan solas y un **Office Script** en TypeScript) y **Power BI** (9 indicadores). Esta muestra trae el libro de Excel con la hoja `BaseBI` que alimenta el tablero; el archivo de Power BI de muestra se agrega en una versión siguiente. Todos los nombres de tiendas, direcciones, teléfonos, tarifas, respuestas e histórico son 100 % ficticios y se generan con semilla fija.

## Qué problema resuelve

En la operación diaria, los pedidos de envío llegaban sueltos por distintos mensajes y había que armar cada guía a mano en la plataforma de la transportadora, buscando ciudad, dirección, peso y tarifa uno por uno. Cuando una solicitud incluía varias tiendas, había que partirla manualmente y llevar el control de pendientes aparte.

Con este flujo:
- Cada solicitud entra estructurada desde un formulario (con hasta 3 tiendas por envío).
- El libro de Excel expande automáticamente 1 fila por tienda, excluye respuestas de prueba sin borrarlas y calcula ciudad, zona, peso (incluyendo un peso volumétrico fijo de 30 kg para cajas) y tarifa.
- La hoja `Gestion Masiva` entrega a la izquierda una plantilla genérica de 13 columnas lista para carga masiva y a la derecha el control operativo: guía manual, jornada con corte a las 12:00, estado (`Pendiente` / `Completada`) y observación automática (`Pendiente hoy`, `Pendiente envío después de corte`, `Pendiente de día anterior`).
- Un botón de Office Script congela la fecha atendida en las filas completadas que aún no la tienen.
- La hoja `BaseBI` consolida 9 indicadores y une la operación actual con el histórico manual para comparar antes y después en Power BI.

## Contexto del proceso

- Trabajo de 2 semanas junto con la usuaria (pruebas desde el 8-nov-2026).
- Cada cambio al libro real se hizo con un Office Script: respaldo, prueba en una copia, paso al libro real y auditoría de solo lectura.
- En uso real desde el 23-nov-2026.
- Rol: dirigí el diseño funcional y la construcción con herramientas de IA (Claude Code y Antigravity), definí la arquitectura del libro y audité cada versión contra los datos con la usuaria. El código lo escribió la IA bajo mi dirección.

## Diagrama del flujo

```text
+--------------------+      +-------------------------------------------------+      +---------------------+
|  Microsoft Forms   | ---> |          Excel (Solicitudes_envio_DEMO)         | ---> |      Power BI       |
|  (Respuestas)      |      |                                                 |      |  (9 indicadores)    |
+--------------------+      |  1. Respuestas     (entrada cruda del form)     |      |                     |
                            |  2. Parametros     (corte 12:00, IDs excluidos) |      |  - Total actual     |
                            |  3. Por tienda     (MATCH/INDEX por título ->   |      |  - Completados      |
                            |                     1 fila por tienda)          |      |  - Pendientes       |
                            |  4. Calculo        (Directorio + Ciudades +     |      |  - Cumplimiento %   |
                            |                     Tarifas; Caja peso = 30)    |      |  - Rezago anterior  |
                            |  5. Gestion Masiva (13 cols carga + 10 control) |      |  - Post-corte       |
                            |     + Office Script: fijar_fecha_atendida.ts    |      |  - Valor total/prom |
                            |  6. Historico      (300 envíos manuales)        |      |  - Antes vs después |
                            |  7. BaseBI         (9 KPIs + tabla unificada)   |      +---------------------+
                            +-------------------------------------------------+
```

## Cómo correrlo

Requisitos: Python 3.12 con `openpyxl` y `pytest` (para la prueba opcional de recálculo real en Microsoft Excel en Windows, también `pywin32`).

```bash
py -3.12 datos/generar_datos.py
py -3.12 excel/armar_excel.py
py -3.12 -m pytest
```

Verificación opcional de recálculo real con Microsoft Excel (trabaja sobre una copia temporal sin tocar el archivo original):

```bash
py -3.12 excel/verificar_con_excel.py
```

## Qué demuestra cada hoja

| Hoja | Rol | Qué demuestra en esta copia de muestra |
| :--- | :--- | :--- |
| `LEEME` | Portada | Aviso de datos ficticios, flujo completo e inventario del libro. |
| `Respuestas` | Entrada | 40 respuestas ficticias de las últimas 3 semanas (1, 2 o 3 tiendas por solicitud; 3 marcadas como prueba). |
| `Por tienda` | Normalización | Expansión a 1 fila por tienda, lectura por título (`MATCH`/`INDEX` sobre `$2:$2`) y exclusión de pruebas sin borrar filas. |
| `Directorio` | Catálogo | 20 tiendas ficticias (`Tienda Centro 01`...`Tienda Bulevar 20`), direcciones `Calle Ficticia` y teléfono `300 000 0000`. |
| `Ciudades` | Catálogo | 10 ciudades de Colombia clasificadas en 3 zonas tarifarias (`Zona 1`, `Zona 2`, `Zona 3`). |
| `Tarifas` | Catálogo | Tarifas ficticias en pesos redondos por tipo (`Caja`, `Paquete`, `Documento`) y zona; `Caja` toma un peso volumétrico fijo de `30` kg desde `Parametros`. |
| `Parametros` | Reglas | Hora de corte (`12:00`), pesos base, fecha de referencia reproducible y lista de `IDs excluidos`. |
| `Calculo` | Motor | Cruce con `Directorio`, `Ciudades` y `Tarifas` usando fórmulas clásicas sin arreglos CSE ni funciones `_xlfn.`. |
| `Gestion Masiva` | Operación | A la izquierda, plantilla genérica de 13 columnas; a la derecha, guía manual, jornada, estado (`Pendiente`/`Completada`) y observación automática. |
| `Historico` | Línea base | 300 envíos ficticios previos hechos a mano para comparar antes y después. |
| `BaseBI` | Analítica | Los 9 indicadores del tablero, desgloses por zona/tipo/jornada y tabla unificada para conectar Power BI. |

## Qué se rompió y cómo se arregló

Durante las pruebas con el formulario real, Microsoft Forms insertó una columna nueva en medio de la tabla de `Respuestas`. Toda fórmula que apuntaba por letra fija de columna (por ejemplo `Respuestas!H3` o un desplazamiento rígido) se corrió una posición y empezó a mezclar tienda, tipo de envío y unidades.

**Cómo se arregló:**
- En `Por tienda`, ninguna fórmula usa letras fijas de columna sobre `Respuestas`.
- Cada campo se ubica por el título exacto de su encabezado en la fila 2 usando `MATCH`/`COINCIDIR` sobre `Respuestas!$2:$2` y se lee con `INDEX`/`INDICE` sobre `Respuestas!$1:$200`:

```excel
=IF(A3="","",INDEX(Respuestas!$1:$200,INDEX($M$3:$M$52,MATCH(A3,$Q$3:$Q$52,1)),MATCH("Tienda "&E3,Respuestas!$2:$2,0)))
```

- El mismo criterio se aplicó en `office-scripts/fijar_fecha_atendida.ts`: busca las columnas `"Estado"` y `"Fecha atendida"` por su título en la fila de encabezados antes de escribir la fecha fija.
- El script `excel/verificar_con_excel.py` reproduce exactamente este fallo sobre una copia temporal: inserta una columna vacía en medio de `Respuestas`, fuerza recálculo completo en Excel y comprueba celda por celda que `Gestion Masiva` devuelve los mismos valores y cero errores.

## Estructura del repositorio

```text
solicitudes-envio-demo/
├── datos/
│   ├── generar_datos.py          # Generador determinista con semilla fija (DATOS FICTICIOS)
│   └── salida/                   # JSON y CSV de ejemplo generados (marcados DATOS FICTICIOS)
├── excel/
│   ├── armar_excel.py            # Construye el libro con openpyxl y fórmulas reales en inglés
│   ├── Solicitudes_envio_DEMO.xlsx
│   └── verificar_con_excel.py    # Prueba con Excel COM (0 errores, conteo e inserción de columna)
├── office-scripts/
│   └── fijar_fecha_atendida.ts   # Botón de Excel Web para congelar la fecha atendida
├── tests/
│   ├── test_datos_y_reglas.py    # Semilla, expansión N tiendas, exclusiones, casos borde y tarifas
│   ├── test_excel_y_script.py    # Estructura del .xlsx, fórmulas MATCH/INDEX y Office Script
│   └── test_privacidad.py        # Verifica ausencia de términos de LISTA_PROHIBIDA (env var)
├── LICENSE                       # Licencia MIT
├── pyproject.toml
└── README.md
```

---

<a id="english-version"></a>

# Shipping Request System (Public Demo)

**Independent project built for a real user. This is a public sample with synthetic data: it contains nothing from the live system.**

This repository demonstrates an operations workflow connecting **Microsoft Forms**, **Excel Online** (live formulas + a TypeScript **Office Script**), and **Power BI** (9 KPIs). This sample ships the Excel workbook with the `BaseBI` sheet that feeds the dashboard; a sample Power BI file comes in a later version. Every store name, address, phone number, rate, form response, and historical record is 100% synthetic and deterministically generated from a fixed seed.

## Problem it solves

In daily operations, shipping requests arrived in unstructured messages and every waybill had to be assembled manually in the carrier portal, looking up city, address, weight, and rate one by one. Multi-store requests had to be split by hand and pending items tracked separately.

This workflow replaces that manual handling:
- Requests arrive through a structured form supporting up to 3 stores per submission.
- Excel expands each submission into 1 row per store, filters out test IDs without deleting rows, and computes city, zone, weight (a fixed volumetric weight of `30` kg for boxes), and rate.
- `Gestion Masiva` places a generic 13-column bulk-upload template on the left and operational tracking on the right: manual waybill number, shift (`Mañana`/`Tarde` with a `12:00` cutoff), status (`Pendiente`/`Completada`), and automatic alert (`Pendiente hoy`, `Pendiente envío después de corte`, `Pendiente de día anterior`).
- An Office Script button stamps a fixed completion date (`Fecha atendida`) on rows marked `Completada` that do not yet have one.
- `BaseBI` computes 9 KPIs and combines live shipments with 300 manual historical records for before/after comparison in Power BI.

## Process context

- 2 weeks of iterative work with the user (testing started Nov 8, 2026).
- Every change to the live workbook was made with an Office Script: backup, test on a copy, apply to the live workbook, and a read-only audit.
- In real daily use since Nov 23, 2026.
- Role: I directed the functional design and the build with AI tools (Claude Code and Antigravity), defined the workbook architecture, and audited every version against the data with the user. The AI wrote the code under my direction.

## Workflow diagram

```text
+--------------------+      +-------------------------------------------------+      +---------------------+
|  Microsoft Forms   | ---> |          Excel (Solicitudes_envio_DEMO)         | ---> |      Power BI       |
|  (Respuestas)      |      |                                                 |      |  (9 KPIs)           |
+--------------------+      |  1. Respuestas     (raw form submissions)       |      |                     |
                            |  2. Parametros     (12:00 cutoff, excluded IDs) |      |  - Current volume   |
                            |  3. Por tienda     (header MATCH/INDEX ->       |      |  - Completed        |
                            |                     1 row per store)            |      |  - Pending          |
                            |  4. Calculo        (Directorio + Ciudades +     |      |  - Fulfillment %    |
                            |                     Tarifas; Box weight = 30)   |      |  - Previous-day lag |
                            |  5. Gestion Masiva (13 upload + 10 tracking)    |      |  - Post-cutoff      |
                            |     + Office Script: fijar_fecha_atendida.ts    |      |  - Total/avg cost   |
                            |  6. Historico      (300 manual shipments)       |      |  - Before vs after  |
                            |  7. BaseBI         (9 KPIs + unified BI table)  |      +---------------------+
                            +-------------------------------------------------+
```

## How to run

Requirements: Python 3.12 with `openpyxl` and `pytest` (plus `pywin32` on Windows for optional live Excel recalculation checks).

```bash
py -3.12 datos/generar_datos.py
py -3.12 excel/armar_excel.py
py -3.12 -m pytest
```

Optional live recalculation check via Microsoft Excel COM (runs on a temporary copy and never modifies the original file):

```bash
py -3.12 excel/verificar_con_excel.py
```

## What each sheet demonstrates

| Sheet | Role | What it demonstrates in this sample |
| :--- | :--- | :--- |
| `LEEME` | Overview | Synthetic-data notice, end-to-end flow, and sheet catalog. |
| `Respuestas` | Input | 40 synthetic form responses from the last 3 weeks (1–3 stores each; 3 test submissions). |
| `Por tienda` | Unpivot | Expands to 1 row per store, looks up columns by header title (`MATCH`/`INDEX` on `$2:$2`), excludes test IDs without deleting rows. |
| `Directorio` | Master data | 20 fictional stores (`Tienda Centro 01`…`Tienda Bulevar 20`), `Calle Ficticia` addresses, phone `300 000 0000`. |
| `Ciudades` | Master data | 10 Colombian cities grouped into 3 rate zones (`Zona 1`, `Zona 2`, `Zona 3`). |
| `Tarifas` | Master data | Round synthetic COP rates by shipment type (`Caja`, `Paquete`, `Documento`) and zone; `Caja` takes a fixed volumetric weight of `30` kg from `Parametros`. |
| `Parametros` | Config | `12:00` shift cutoff, base weights, reproducible demo reference date, and `IDs excluidos` list. |
| `Calculo` | Engine | Joins `Directorio`, `Ciudades`, and `Tarifas` using classic non-CSE, non-`_xlfn.` formulas. |
| `Gestion Masiva` | Operations | Left: generic 13-column carrier upload template; right: manual waybill, shift, status (`Pendiente`/`Completada`), and automatic alert. |
| `Historico` | Baseline | 300 synthetic manual shipments prior to rollout for before/after comparison. |
| `BaseBI` | Analytics | 9 Power BI KPIs, breakdowns by zone/type/shift, and unified fact table. |

## What broke and how it was fixed

During live testing, Microsoft Forms inserted a new column in the middle of the `Respuestas` sheet. Formulas referencing fixed column letters shifted by one column and started mixing store names, shipment types, and quantities.

**The fix:**
- No formula in `Por tienda` references hardcoded column letters on `Respuestas`.
- Every field is located dynamically by its exact header title in row 2 using `MATCH` over `Respuestas!$2:$2` and retrieved via `INDEX` over `Respuestas!$1:$200`.
- `office-scripts/fijar_fecha_atendida.ts` follows the same principle, locating `"Estado"` and `"Fecha atendida"` by header text before stamping the fixed date.
- `excel/verificar_con_excel.py` reproduces this exact failure mode on a temporary copy: it inserts a blank column in the middle of `Respuestas`, forces a full Excel recalculation, and asserts cell-by-cell that `Gestion Masiva` produces identical values with zero errors.

## License

MIT License. See [LICENSE](LICENSE).
