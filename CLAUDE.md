# CLAUDE.md — ft_pipeline.py

## ¿Qué hace este script?

`ft_pipeline.py` es un pipeline de Python que toma archivos Excel de First Trust, los clasifica por categoría de producto y genera dos reportes listos para análisis. Todo ocurre en una sola ejecución, sin pasos intermedios.

```
[Datos.xlsx]  ──────────────────────────────► Datos_por_clasificacion.xlsx
                                               (5 hojas, una por categoría)

[MARKET INDEX.xlsx]
[FT universe.xlsx]         ──────────────► FT_ETFs_output.xlsx
[Ft universe vs S&P500.xlsx]               (5 hojas: Indices, Factores,
[ft universe vs benchmark.xlsx]             Temáticos, AlphaDex, Global)
```

---

## Estructura de la carpeta

Todos los archivos deben estar **en la misma carpeta** que el script:

```
First trust universe evolve/
├── ft_pipeline.py                   ← script principal
├── Datos.xlsx                       ← entrada paso 1
├── MARKET INDEX.xlsx                ← entrada paso 2
├── FT universe.xlsx                 ← entrada paso 2
├── Ft universe vs S&P500.xlsx       ← entrada paso 2
├── ft universe vs benchmark.xlsx    ← entrada paso 2
├── Datos_por_clasificacion.xlsx     ← salida (generada)
└── FT_ETFs_output.xlsx              ← salida (generada)
```

> El script detecta su propia ubicación automáticamente con `os.path.dirname(os.path.abspath(__file__))`. No importa desde qué carpeta lo ejecutes — siempre busca los archivos junto a él.

---

## Requisitos

### Python
Python 3.8 o superior.

### Librerías
```bash
pip install pandas openpyxl
```

### Archivos de entrada
Los 5 Excels mencionados arriba deben existir con esos nombres exactos (incluyendo mayúsculas y espacios).

---

## Cómo ejecutar

```bash
python ft_pipeline.py
```

### Salida esperada en consola

```
============================================================
PASO 1: Dividiendo Datos.xlsx por categoría
============================================================
  Factores: 24 ETFs
  Tematicos_1: 25 ETFs
  Tematicos_2: 9 ETFs
  AlphaDEX_Global_International: 12 ETFs
  Global_International: 9 ETFs

Archivo generado: .../Datos_por_clasificacion.xlsx

============================================================
PASO 2: Generando reporte consolidado
============================================================
Leyendo archivos fuente...
  vs S&P500:    XX fondos
  vs benchmark: XX fondos
  Join vs S&P500:    XX/XX filas con Alpha
  Join vs benchmark: XX/XX filas con Alpha

Archivo guardado: .../FT_ETFs_output.xlsx
  Indices:              X índices
  Factores:             24 tickers
  Temáticos:            34 tickers
  AlphaDex Global Int:  12 tickers
  Global International: 9 tickers

Pipeline completo.
```

---

## Clasificación de ETFs

El script contiene internamente el catálogo de 79 ETFs dividido en 5 categorías:

| Categoría | # ETFs | Ejemplos |
|---|---|---|
| `Factores` | 24 | DDIV, TDIV, RDVY, FVD, FEX… |
| `Tematicos_1` | 25 | FDN, CIBR, SKYY, GRID, FBT… |
| `Tematicos_2` | 9 | FCG, FTXN, QABA, FRI, QTEC… |
| `AlphaDEX_Global_International` | 12 | FDT, FEM, FPA, FEUZ, FJP… |
| `Global_International` | 9 | RNEM, IFV, NFTY, FPXI, FTGC… |

El orden dentro de cada lista es el orden en que aparecen en los Excels de salida.

---

## Descripción detallada de cada paso

### PASO 1 — `Datos_por_clasificacion.xlsx`

**Entrada:** `Datos.xlsx`
- Fila 1 (índice 0): vacía — el script la salta con `header=1`
- Fila 2 (índice 1): encabezados de columna
- Debe tener una columna llamada exactamente `Ticker`

**Proceso:**
1. Lee el Excel completo y elimina filas completamente vacías.
2. Para cada categoría, filtra las filas cuyo `Ticker` pertenece a esa categoría.
3. Ordena las filas según el orden canónico del catálogo (no alfabético).
4. Escribe cada categoría en su propia hoja.

**Salida:** `Datos_por_clasificacion.xlsx` con 5 hojas:
- `Factores`
- `Tematicos_1`
- `Tematicos_2`
- `AlphaDEX_Global_International`
- `Global_International`

---

### PASO 2 — `FT_ETFs_output.xlsx`

#### Archivos de entrada y qué aporta cada uno

**`MARKET INDEX.xlsx`**
Contiene los índices de mercado (S&P 500, Russell 2000, MSCI, etc.). Se usa para:
- Llenar la hoja `Indices` del reporte (retornos YTD/1Y/3Y/5Y/10Y y P/E de cada índice).
- Hacer lookup del P/E del índice benchmark de cada fondo (`pe_indice`).

**`FT universe.xlsx` — hoja `ft universe`**
Fuente principal. Contiene una fila por fondo con todas las métricas fundamentales:
- AUM, expense ratio, retornos, dividend yield, P/E, ROA, ROE, leverage, volatilidad, benchmark asignado, market cap promedio.
- El script filtra automáticamente filas de resumen al final (solo conserva filas donde `Ticker` sea texto alfabético puro).

**`Ft universe vs S&P500.xlsx`**
Contiene el Alpha de cada fondo vs el S&P 500 a 1, 3 y 5 años.
- El script detecta dinámicamente la fila de encabezado buscando `"Group/Investment"`.
- Extrae las primeras 3 columnas con datos como `alpha_sp_1y`, `alpha_sp_3y`, `alpha_sp_5y`.
- Fallback a posiciones [1, 2, 3] si la detección falla.

**`ft universe vs benchmark.xlsx`**
Contiene el Alpha de cada fondo vs su benchmark propio, y el % de peers que supera, a 1, 3 y 5 años.
- Detecta columnas de Alpha buscando `"Alpha"` en el encabezado.
- Detecta columnas de % peers buscando `"%"` en el encabezado.
- Extrae 6 columnas: `alpha_bench_1y/3y/5y` y `pct_peer_1y/3y/5y`.
- Fallback a posiciones conocidas [1,5,9] y [3,7,11] si la detección falla.

#### Merge

Los 4 DataFrames se unen por nombre del fondo (columna `Name`, ignorando espacios extra):

```
FT universe  ←─ LEFT JOIN ─→  vs S&P500
             ←─ LEFT JOIN ─→  vs benchmark
```

Los fondos sin Alpha disponible quedan con celdas vacías (no se pierden del reporte).

#### Campos calculados

| Campo nuevo | Fórmula | Descripción |
|---|---|---|
| `pe_indice` | lookup por `Primary Prospectus Benchmark` en MARKET INDEX | P/E del índice que usa el fondo como benchmark |
| `aum_bn` | `Fund Size In USD` / 1,000,000,000 | AUM en miles de millones |
| `avg_mkt_bn` | `Average Market Cap (mil)` / 1,000 | Market cap promedio del portafolio en miles de millones |

#### Hojas del reporte de salida

**`Indices`**
- Fila 1: merge C1:G1 con etiqueta "PERFORMANCE"
- Fila 2: encabezados (INDEX, YTD, 1Y, 3Y, 5Y, 10Y, P/E)
- Datos desde fila 3

**`Factores`** — encabezados en fila 4, sin merges de grupo
- Columnas: Nombre, Ticker, Benchmark, AUM, Expense Ratio, YTD/1Y/3Y/5Y, Alpha S&P (1/3/5Y), Alpha benchmark (1/3/5Y), % Peer (1/3/5Y), P/E Índice, P/E propio, Dividend Yield, Market Cap, ROA, ROE, Leverage, Volatilidad, SIC*, Peers*, Comentarios*

**`Temáticos`** — encabezados en fila 3, merges en fila 2
- Fila 2: `Performance` (cols 7-10), `Performance ALPHA` (cols 11-13), `Performance vs benchmark` (cols 14-19)
- Sin P/E propio del fondo

**`AlphaDex Global International`** — encabezados en fila 3, merge en fila 2
- Fila 2: `Performance` (cols 7-19)
- Con P/E propio del fondo

**`Global International`** — mismo formato que AlphaDex

> *Columnas SIC, Peers y Comentarios quedan en blanco para llenado manual.

---

## Qué hacer si algo falla

### Error: archivo no encontrado
```
FileNotFoundError: ... MARKET INDEX.xlsx
```
Verificar que el archivo existe en la misma carpeta que `ft_pipeline.py` y que el nombre coincide exactamente (mayúsculas, espacios, extensión).

### Error: hoja no encontrada
```
ValueError: Worksheet named 'ft universe' not found
```
El archivo `FT universe.xlsx` debe tener una hoja llamada exactamente `ft universe`.

### Error: columna Ticker no encontrada
```
KeyError: 'Ticker'
```
En `Datos.xlsx`, la columna de tickers debe llamarse exactamente `Ticker`. Revisar que la fila de encabezados esté en la fila 2 del Excel (fila 1 vacía).

### Alpha con 0 matches
```
Join vs S&P500: 0/XX filas con Alpha
```
El merge por `Name` no encontró coincidencias. Verificar que los nombres de fondos en `FT universe.xlsx` y en los archivos comparativos sean idénticos (sin caracteres extra, sin abreviaciones distintas).

---

## Modificaciones frecuentes

### Agregar un ticker a una categoría existente
Buscar el diccionario `etfs` al inicio del script y añadir el ticker a la lista correspondiente. El orden en la lista determina el orden en el Excel.

### Cambiar las columnas de una hoja
Buscar `COLS_FACTORES`, `COLS_TEMATICOS` o `COLS_ALPHADEX` en el script. Cada columna es una tupla `("Encabezado", "nombre_columna_en_dataframe")`. Si el campo es `None`, la celda queda en blanco.

### Cambiar los archivos de entrada o salida
Modificar las constantes al inicio del script (después de `BASE =`):
```python
DATOS_ENTRADA = os.path.join(BASE, "mi_archivo.xlsx")
```

### Agregar una nueva categoría de ETFs
1. Agregar la clave y lista al diccionario `etfs`.
2. Agregar el DataFrame filtrado en el bloque `dfs = {...}`.
3. Crear la hoja con `wb.create_sheet(...)` y `write_product_sheet(...)`.

---

## Dependencias

```
pandas>=1.3
openpyxl>=3.0
```

Instalar con:
```bash
pip install pandas openpyxl
```
