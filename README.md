# First Trust Universe — Pipeline de Reportes

Script de Python que toma cinco archivos Excel de First Trust, los combina y genera dos reportes listos para análisis: uno con los ETFs divididos por categoría y otro con el universo completo enriquecido con métricas de Alpha y desempeño.

---

## ¿Qué genera el script?

| Archivo de salida | Descripción |
|---|---|
| `Datos_por_clasificacion.xlsx` | Los ETFs de `Datos.xlsx` separados en hojas por categoría (Factores, Temáticos, AlphaDEX, Global) |
| `FT_ETFs_output.xlsx` | Reporte maestro con 5 hojas: índices de mercado + los 4 grupos de ETFs con todas sus métricas consolidadas |

---

## Requisitos

### Python
Versión 3.8 o superior. Verificar con:
```bash
python --version
```

### Librerías
```bash
pip install pandas openpyxl
```

### Archivos en la carpeta
Todos los archivos (el script y los Excels) deben estar **en la misma carpeta**:

```
First trust universe evolve/
├── ft_pipeline.py
├── Datos.xlsx
├── MARKET INDEX.xlsx
├── FT universe.xlsx
├── Ft universe vs S&P500.xlsx
└── ft universe vs benchmark.xlsx
```

> Los nombres de los archivos deben ser exactos, incluyendo mayúsculas, minúsculas y espacios.

---

## Cómo ejecutar

```bash
python ft_pipeline.py
```

El script imprime el progreso en consola y avisa cuando termina. Los dos archivos de salida quedan en la misma carpeta.

---

## Los archivos Excel de entrada — qué son y qué deben contener

### 1. `Datos.xlsx`
**¿De dónde sale?** Exportación manual o descarga de datos de los ETFs de First Trust.

**¿Qué contiene?** Una tabla con una fila por ETF y múltiples columnas de métricas. La estructura esperada es:
- **Fila 1 (Excel):** vacía — el script la ignora automáticamente.
- **Fila 2 (Excel):** encabezados de columna.
- **Desde fila 3:** una fila por ETF.

**Columna obligatoria:** `Ticker` — el script usa esta columna para identificar y clasificar cada ETF.

**¿Para qué lo usa el script?** Solo para el **Paso 1**: divide esta tabla en hojas separadas según la categoría de cada ticker. Las demás métricas de esta tabla pasan tal cual a `Datos_por_clasificacion.xlsx`.

---

### 2. `MARKET INDEX.xlsx`
**¿De dónde sale?** Exportación de la plataforma Morningstar (o similar) con los índices de mercado de referencia.

**¿Qué contiene?** Una tabla con una fila por índice (S&P 500, Russell 2000, MSCI EAFE, etc.). Las columnas que usa el script son:

| Columna | Descripción |
|---|---|
| `Name` | Nombre del índice. Se usa como clave para hacer el lookup del P/E por fondo. |
| `Total Ret YTD (Daily) USD` | Retorno en lo que va del año |
| `Total Ret 1 Yr (Daily) USD` | Retorno 1 año |
| `Total Ret Annlzd 3 Yr (Daily) USD` | Retorno anualizado 3 años |
| `Total Ret Annlzd 5 Yr (Daily) USD` | Retorno anualizado 5 años |
| `Total Ret Annlzd 10 Yr (Daily) USD` | Retorno anualizado 10 años |
| `P/E Ratio (TTM) (Long)` | P/E trailing twelve months del índice |

**¿Para qué lo usa el script?**
- Llena la hoja `Indices` del reporte final con los retornos y P/E de cada índice.
- Para cada fondo, busca el nombre de su benchmark (columna `Primary Prospectus Benchmark` de FT universe) en este archivo y extrae el P/E correspondiente → columna `P/E Indice` en el reporte.

---

### 3. `FT universe.xlsx`
**¿De dónde sale?** Exportación de Morningstar con el universo completo de ETFs de First Trust. Hoja llamada `ft universe`.

**¿Qué contiene?** La fuente principal de datos. Una fila por fondo con todas las métricas fundamentales. Las columnas que usa el script:

| Columna | Descripción |
|---|---|
| `Ticker` | Símbolo del ETF |
| `Name` | Nombre completo del fondo (clave para los merges) |
| `Primary Prospectus Benchmark` | Nombre del índice benchmark del fondo |
| `Fund Size In USD` | AUM en dólares (el script lo convierte a miles de millones) |
| `Annual Report Net Expense Ratio` | Expense ratio neto |
| `Total Ret YTD (Daily) USD` | Retorno YTD |
| `Total Ret 1 Yr (Daily) USD` | Retorno 1 año |
| `Total Ret Annlzd 3 Yr (Daily) USD` | Retorno anualizado 3 años |
| `Total Ret Annlzd 5 Yr (Daily) USD` | Retorno anualizado 5 años |
| `Dividend Yield (Long)` | Rendimiento por dividendos del portafolio |
| `Average Market Cap (mil) (Long) Portfolio Currency` | Market cap promedio del portafolio en millones (el script lo convierte a miles de millones) |
| `P/E Ratio (TTM) (Long)` | P/E propio del portafolio del fondo |
| `ROA % (TTM) (Long)` | Retorno sobre activos |
| `ROE % (TTM) (Long)` | Retorno sobre capital |
| `Debt to Capital % (trailing) (Long)` | Apalancamiento |
| `Standard Deviation Gross Return 1Yr (Qrt End)` | Volatilidad anualizada (1 año) |

**Nota importante:** El archivo puede tener filas de resumen o totales al final. El script las filtra automáticamente: solo conserva filas donde `Ticker` sea texto alfabético puro (e.g., `CIBR`, `FDN`); descarta números, texto mixto o celdas vacías.

**Hoja requerida:** El Excel debe tener una hoja llamada exactamente `ft universe`.

---

### 4. `Ft universe vs S&P500.xlsx`
**¿De dónde sale?** Reporte de Morningstar de comparación de fondos contra el S&P 500. Hoja llamada `Hoja1`.

**¿Qué contiene?** Alpha de cada fondo respecto al S&P 500 a diferentes plazos. El formato tiene una fila especial de encabezado que dice `"Group/Investment"` en la primera columna — el script la detecta automáticamente.

| Dato extraído | Descripción |
|---|---|
| Columna 0 | Nombre del fondo (`Name`) — se usa para el merge |
| Primera columna de datos | `Alpha vs S&P500 a 1 año` |
| Segunda columna de datos | `Alpha vs S&P500 a 3 años` |
| Tercera columna de datos | `Alpha vs S&P500 a 5 años` |

**Nota:** El script ignora filas que empiezan con `"Benchmark"` (son las filas del S&P 500 mismo, no de fondos).

---

### 5. `ft universe vs benchmark.xlsx`
**¿De dónde sale?** Reporte de Morningstar de comparación de cada fondo contra su propio benchmark (no contra el S&P). Hoja llamada `Hoja1`.

**¿Qué contiene?** Alpha vs benchmark propio y el porcentaje de peers que el fondo supera, a 1, 3 y 5 años. Mismo formato de `"Group/Investment"` en el encabezado.

| Dato extraído | Descripción |
|---|---|
| Columna 0 | Nombre del fondo (`Name`) — se usa para el merge |
| Columnas con `"Alpha"` en el encabezado | Alpha vs benchmark a 1, 3 y 5 años |
| Columnas con `"%"` en el encabezado | % de peers superados a 1, 3 y 5 años |

**Nota:** El script detecta las columnas por el texto del encabezado. Si el formato de Morningstar cambia, puede haber que revisar esta lógica (ver sección de Troubleshooting).

---

## Las categorías de ETFs

El script clasifica automáticamente 79 ETFs en 5 categorías:

| Categoría | ETFs | Descripción |
|---|---|---|
| **Factores** | 24 | ETFs de factor investing: dividendos, calidad, valor, baja volatilidad, momentum |
| **Temáticos 1** | 25 | ETFs temáticos principales: tecnología, ciberseguridad, energía limpia, infraestructura, biotecnología |
| **Temáticos 2** | 9 | ETFs temáticos complementarios: gas natural, real estate, energía, fintech |
| **AlphaDEX Global/International** | 12 | ETFs internacionales con metodología AlphaDEX (países y regiones) |
| **Global International** | 9 | ETFs de mercados globales/internacionales sin metodología AlphaDEX |

Para ver o modificar qué tickers pertenecen a cada categoría, buscar el diccionario `etfs` al inicio de `ft_pipeline.py`.

---

## Las hojas del reporte `FT_ETFs_output.xlsx`

### Hoja `Indices`
Retornos de los índices de mercado de referencia (viene de `MARKET INDEX.xlsx`).

| Columna | Descripción |
|---|---|
| INDEX | Nombre del índice |
| YTD | Retorno en lo que va del año |
| 1Y | Retorno 1 año |
| 3Y | Retorno anualizado 3 años |
| 5Y | Retorno anualizado 5 años |
| 10Y | Retorno anualizado 10 años |
| P/E | P/E trailing del índice |

### Hojas `Factores`, `Temáticos`, `AlphaDex Global International`, `Global International`
Cada hoja contiene los ETFs de esa categoría con las siguientes métricas consolidadas:

| Sección | Columnas |
|---|---|
| Identificación | Nombre, Ticker, Benchmark |
| Desempeño del fondo | AUM (Bn), Expense Ratio, YTD, 1Y, 3Y, 5Y |
| Alpha vs S&P 500 | Alpha 1Y, 3Y, 5Y |
| Alpha vs benchmark propio | Alpha 1Y, 3Y, 5Y + % Peers superados 1Y, 3Y, 5Y |
| Valoración | P/E Índice, P/E propio del portafolio* |
| Fundamentales | Dividend Yield, Market Cap Prom (Bn), ROA, ROE, Leverage, Volatilidad |
| Manual | SIC, Peers, Comentarios (se llenan a mano) |

*La columna P/E propio no aparece en la hoja Temáticos.

---

## Troubleshooting

### "FileNotFoundError: ... no such file"
El archivo no está en la misma carpeta que el script, o el nombre tiene una diferencia (mayúscula, espacio, extensión). Verificar que los nombres sean exactamente:
- `Datos.xlsx`
- `MARKET INDEX.xlsx`
- `FT universe.xlsx`
- `Ft universe vs S&P500.xlsx`
- `ft universe vs benchmark.xlsx`

### "Worksheet named 'ft universe' not found"
El archivo `FT universe.xlsx` no tiene una hoja llamada `ft universe`. Abrir el Excel y verificar el nombre exacto de la pestaña.

### "Worksheet named 'Hoja1' not found"
Los archivos `Ft universe vs S&P500.xlsx` o `ft universe vs benchmark.xlsx` no tienen hoja `Hoja1`. El script busca esa hoja por defecto. Renombrar la pestaña correspondiente en el Excel.

### "No se encontró fila 'Group/Investment'"
Los archivos comparativos de Morningstar no tienen la fila de encabezado esperada. Abrirlos y verificar que la primera columna de datos tenga el texto `Group/Investment` en alguna fila.

### "KeyError: 'Ticker'"
En `Datos.xlsx`, la columna de tickers no se llama exactamente `Ticker`. Abrir el archivo y corregir el encabezado.

### `Join vs S&P500: 0/XX filas con Alpha`
El merge por nombre de fondo no encontró coincidencias entre `FT universe.xlsx` y los archivos comparativos. Los nombres de los fondos deben ser idénticos en ambos. Comparar manualmente algunas filas para identificar diferencias (espacios extra, caracteres especiales, abreviaciones distintas).

---

## Modificar el script

### Agregar un ticker a una categoría
Abrir `ft_pipeline.py`, buscar el diccionario `etfs` al inicio y añadir el ticker a la lista correspondiente. El orden en la lista determina el orden de filas en el Excel de salida.

### Quitar un ticker
Eliminarlo de la lista en `etfs`. Si el ticker tampoco debe aparecer en `Datos_por_clasificacion.xlsx`, no hay que hacer nada más.

### Cambiar qué columnas aparecen en el reporte
Buscar `COLS_FACTORES`, `COLS_TEMATICOS` o `COLS_ALPHADEX` en el script. Cada columna es una tupla `("Encabezado que se ve en Excel", "nombre_columna_en_dataframe")`. Agregar, quitar o reordenar tuplas según se necesite.

### Los archivos de Morningstar cambiaron de formato
Si las columnas de Alpha o % peers cambian de nombre en el encabezado, el script puede no detectarlas. En ese caso, revisar las funciones `parse_vs_sp500` y `parse_vs_benchmark` y ajustar los criterios de detección (`"Alpha"` y `"%"`) o los fallbacks de posición (`[1, 5, 9]` y `[3, 7, 11]`).
