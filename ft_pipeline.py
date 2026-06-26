"""
ft_pipeline.py — Pipeline completo First Trust Universe

Ejecutar desde cualquier carpeta:
    python ft_pipeline.py

Archivos de entrada requeridos (en la misma carpeta que este script):
    - Datos.xlsx
    - MARKET INDEX.xlsx
    - FT universe.xlsx
    - Ft universe vs S&P500.xlsx
    - ft universe vs benchmark.xlsx

Archivos de salida generados (en la misma carpeta):
    - Datos_por_clasificacion.xlsx
    - FT_ETFs_output.xlsx
"""

import os
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment

# Carpeta donde vive este script — todas las rutas son relativas a ella
BASE = os.path.dirname(os.path.abspath(__file__))

# ============================================================
# CLASIFICACIÓN DE ETFs
# ============================================================

etfs = {
    "Factores": [
        "DDIV", "TDIV", "FYC", "FAD", "FTC", "SHRY", "FDL", "FNY",
        "RDVY", "KNGZ", "FEX", "FVD", "FTDS", "SDVY", "FNX", "FTA",
        "FYX", "FCFY", "FGD", "FID", "FAB", "FNK", "FDD", "FYT"
    ],
    "Tematicos_1": [
        "FDNI", "FDN", "LEGR", "CIBR", "FTXL", "AIRR", "ISHP", "SKYY",
        "RBLD", "GRID", "FIW", "NXTG", "FBT", "BNGE", "ARVR", "FTXH",
        "MDEV", "EKG", "FTRI", "FAN", "CARZ", "FTAG", "ROBT", "DTRE",
        "QCLN"
    ],
    "Tematicos_2": [
        "FTXG", "FCG", "FTXN", "QABA", "FTXO",
        "FTXR", "FRI", "QTEC", "MISL"
    ],
    "AlphaDEX_Global_International": [
        "FDT", "FDTS", "FEM", "FEMS", "FPA", "FEP",
        "FEUZ", "FCA", "FGM", "FJP", "FLN", "FXZ"
    ],
    "Global_International": [
        "RNEM", "IFV", "NFTY", "FICS",
        "FPXI", "FPXE", "EMDM", "FTHF", "FTGC"
    ],
}

# ============================================================
# PASO 1 — Dividir Datos.xlsx por categoría
# ============================================================

DATOS_ENTRADA = os.path.join(BASE, "Datos.xlsx")
DATOS_SALIDA  = os.path.join(BASE, "Datos_por_clasificacion.xlsx")

print("=" * 60)
print("PASO 1: Dividiendo Datos.xlsx por categoría")
print("=" * 60)

# Fila 0 en blanco, fila 1 es el encabezado
df_datos = pd.read_excel(DATOS_ENTRADA, sheet_name=0, header=1)
df_datos = df_datos.dropna(how="all")

with pd.ExcelWriter(DATOS_SALIDA, engine="openpyxl") as writer:
    for hoja, tickers in etfs.items():
        orden = {t: i for i, t in enumerate(tickers)}
        subset = df_datos[df_datos["Ticker"].isin(tickers)].copy()
        subset["_orden"] = subset["Ticker"].map(orden)
        subset = subset.sort_values("_orden").drop(columns="_orden")
        subset.to_excel(writer, sheet_name=hoja, index=False)
        print(f"  {hoja}: {len(subset)} ETFs")

print(f"\nArchivo generado: {DATOS_SALIDA}")

# ============================================================
# PASO 2 — Generar reporte consolidado
# ============================================================

MARKET_INDEX = os.path.join(BASE, "MARKET INDEX.xlsx")
FT_UNIVERSE  = os.path.join(BASE, "FT universe.xlsx")
VS_SP500     = os.path.join(BASE, "Ft universe vs S&P500.xlsx")
VS_BENCHMARK = os.path.join(BASE, "ft universe vs benchmark.xlsx")
OUTPUT       = os.path.join(BASE, "FT_ETFs_output.xlsx")

BOLD   = Font(bold=True)
CENTER = Alignment(horizontal="center", vertical="center")

print()
print("=" * 60)
print("PASO 2: Generando reporte consolidado")
print("=" * 60)

# ----- Lectura -----
print("Leyendo archivos fuente...")
df_market = pd.read_excel(MARKET_INDEX)
df_univ   = pd.read_excel(FT_UNIVERSE, sheet_name="ft universe")
df_univ   = df_univ[df_univ["Ticker"].apply(
    lambda x: isinstance(x, str) and x.strip().isalpha()
)].reset_index(drop=True)

# ----- Parsing archivos comparativos -----
def _find_header_row(filepath, sheet="Hoja1"):
    raw = pd.read_excel(filepath, sheet_name=sheet, header=None)
    for i, row in raw.iterrows():
        if str(row.iloc[0]).strip() == "Group/Investment":
            return raw, i
    raise ValueError(f"No se encontró fila 'Group/Investment' en {filepath}")

def _valid_data_rows(data):
    col0 = data.iloc[:, 0]
    mask = col0.notna() & ~col0.astype(str).str.startswith("Benchmark")
    return data[mask].reset_index(drop=True)

def parse_vs_sp500(filepath):
    raw, hrow = _find_header_row(filepath)
    data = _valid_data_rows(raw.iloc[hrow + 1:].reset_index(drop=True))
    hdr = raw.iloc[hrow]
    alpha_cols = [i for i in range(1, len(hdr)) if pd.notna(hdr.iloc[i])][:3]
    if len(alpha_cols) < 3:
        alpha_cols = [1, 2, 3]
    out = data[[0] + alpha_cols].copy()
    out.columns = ["Name", "alpha_sp_1y", "alpha_sp_3y", "alpha_sp_5y"]
    return out

def parse_vs_benchmark(filepath):
    raw, hrow = _find_header_row(filepath)
    data = _valid_data_rows(raw.iloc[hrow + 1:].reset_index(drop=True))
    hdr = raw.iloc[hrow]
    alpha_cols = [i for i in range(1, len(hdr))
                  if pd.notna(hdr.iloc[i]) and "Alpha" in str(hdr.iloc[i])]
    pct_cols   = [i for i in range(1, len(hdr))
                  if pd.notna(hdr.iloc[i]) and "%" in str(hdr.iloc[i])]
    if len(alpha_cols) < 3 or len(pct_cols) < 3:
        alpha_cols = [1, 5, 9]
        pct_cols   = [3, 7, 11]
    sel = [0, alpha_cols[0], pct_cols[0],
               alpha_cols[1], pct_cols[1],
               alpha_cols[2], pct_cols[2]]
    out = data[sel].copy()
    out.columns = ["Name",
                   "alpha_bench_1y", "pct_peer_1y",
                   "alpha_bench_3y", "pct_peer_3y",
                   "alpha_bench_5y", "pct_peer_5y"]
    return out

df_sp500 = parse_vs_sp500(VS_SP500)
df_bench = parse_vs_benchmark(VS_BENCHMARK)
print(f"  vs S&P500:    {len(df_sp500)} fondos")
print(f"  vs benchmark: {len(df_bench)} fondos")

# ----- Merge -----
df_univ["_k"]  = df_univ["Name"].str.strip()
df_sp500["_k"] = df_sp500["Name"].str.strip()
df_bench["_k"] = df_bench["Name"].str.strip()

df = df_univ.merge(df_sp500.drop("Name", axis=1), on="_k", how="left")
df = df.merge(df_bench.drop("Name", axis=1), on="_k", how="left")

matched_sp500 = df["alpha_sp_1y"].notna().sum()
matched_bench = df["alpha_bench_1y"].notna().sum()
print(f"  Join vs S&P500:    {matched_sp500}/{len(df)} filas con Alpha")
print(f"  Join vs benchmark: {matched_bench}/{len(df)} filas con Alpha")

# Campos derivados
pe_map = df_market.set_index("Name")["P/E Ratio (TTM) (Long)"].to_dict()
df["pe_indice"] = df["Primary Prospectus Benchmark"].map(pe_map)
df["aum_bn"]    = pd.to_numeric(df["Fund Size In USD"], errors="coerce") / 1e9
df["avg_mkt_bn"] = pd.to_numeric(
    df["Average Market Cap (mil) (Long) Portfolio Currency"], errors="coerce") / 1000

# ----- Filtrado ordenado por categoría -----
def filter_ordered(source, tickers):
    out = source[source["Ticker"].isin(tickers)].copy()
    out["Ticker"] = pd.Categorical(out["Ticker"], categories=tickers, ordered=True)
    return out.sort_values("Ticker").reset_index(drop=True)

dfs = {
    "Factores":  filter_ordered(df, etfs["Factores"]),
    "Tematicos": filter_ordered(df, etfs["Tematicos_1"] + etfs["Tematicos_2"]),
    "AlphaDex":  filter_ordered(df, etfs["AlphaDEX_Global_International"]),
    "Global":    filter_ordered(df, etfs["Global_International"]),
}

# ----- Definición de columnas por hoja -----
_COMMON_ALPHA = [
    ("Alpha (S&P) (1-year)",       "alpha_sp_1y"),
    ("Alpha (S&P) 3 year",         "alpha_sp_3y"),
    ("Alpha (S&P) 5 year",         "alpha_sp_5y"),
    ("Alpha (benchmark) 1 Y",      "alpha_bench_1y"),
    ("% of Peer Group Beaten 1 Y", "pct_peer_1y"),
    ("Alpha (benchmark) 3 Y",      "alpha_bench_3y"),
    ("% of Peer Group Beaten 3 Y", "pct_peer_3y"),
    ("Alpha (benchmark) 5 Y",      "alpha_bench_5y"),
    ("% of Peer Group Beaten 5Y",  "pct_peer_5y"),
]
_COMMON_FUND = [
    ("AUM (Bn)",      "aum_bn"),
    ("Expense Ratio", "Annual Report Net Expense Ratio"),
    ("YTD",           "Total Ret YTD (Daily) USD"),
    ("1 year",        "Total Ret 1 Yr (Daily) USD"),
    ("3 year",        "Total Ret Annlzd 3 Yr (Daily) USD"),
    ("5 year",        "Total Ret Annlzd 5 Yr (Daily) USD"),
]
_COMMON_FUND_END = [
    ("Dividend Yield",          "Dividend Yield (Long)"),
    ("Average Market Cap (Bn)", "avg_mkt_bn"),
    ("ROA",                     "ROA % (TTM) (Long)"),
    ("ROE",                     "ROE % (TTM) (Long)"),
    ("Leverage",                "Debt to Capital % (trailing) (Long)"),
    ("Volatility (1-year)",     "Standard Deviation Gross Return 1Yr (Qrt End)"),
    ("SIC",                     None),
    ("Peers",                   None),
    ("Comentarios",             None),
]

COLS_FACTORES = (
    [("Nombre",    "Name"),
     ("Ticker2",   "Ticker"),
     ("Benchmark", "Primary Prospectus Benchmark")]
    + _COMMON_FUND
    + _COMMON_ALPHA
    + [("P/E Indice", "pe_indice"),
       ("P/E ",       "P/E Ratio (TTM) (Long)")]
    + _COMMON_FUND_END
)

COLS_TEMATICOS = (
    [("Ticker",    "Ticker"),
     ("Nombre",    "Name"),
     ("Ticker2",   "Ticker"),
     ("Benchmark", "Primary Prospectus Benchmark")]
    + _COMMON_FUND
    + _COMMON_ALPHA
    + [("P/E Indice", "pe_indice")]
    + _COMMON_FUND_END
)

COLS_ALPHADEX = (
    [("Ticker",    "Ticker"),
     ("Nombre",    "Name"),
     ("Ticker",    "Ticker"),
     ("Benchmark", "Primary Prospectus Benchmark")]
    + _COMMON_FUND
    + _COMMON_ALPHA
    + [("P/E Indice", "pe_indice"),
       ("P/E ",       "P/E Ratio (TTM) (Long)")]
    + _COMMON_FUND_END
)

# ----- Escritura -----
def write_product_sheet(ws, col_defs, data_df, header_row, merges=None):
    if merges:
        for (c1, c2, label) in merges:
            if c1 == c2:
                ws.cell(row=2, column=c1, value=label).font = BOLD
            else:
                ws.merge_cells(start_row=2, start_column=c1,
                                end_row=2, end_column=c2)
                cell = ws.cell(row=2, column=c1, value=label)
                cell.font = BOLD
                cell.alignment = CENTER

    for ci, (hdr, _) in enumerate(col_defs, 1):
        ws.cell(row=header_row, column=ci, value=hdr).font = BOLD

    for ri, (_, row) in enumerate(data_df.iterrows(), header_row + 1):
        for ci, (_, src) in enumerate(col_defs, 1):
            val = None if src is None else row.get(src)
            if pd.isna(val) if val is not None else False:
                val = None
            ws.cell(row=ri, column=ci, value=val)

wb = openpyxl.Workbook()
wb.remove(wb.active)

# Hoja Indices
ws_idx = wb.create_sheet("Indices")
ws_idx.merge_cells("C1:G1")
ws_idx["C1"].value     = "PERFORMANCE"
ws_idx["C1"].font      = BOLD
ws_idx["C1"].alignment = CENTER

for ci, h in enumerate([None, "INDEX", "YTD", "1Y", "3Y", "5Y", "10Y", "P/E"], 1):
    cell = ws_idx.cell(row=2, column=ci, value=h)
    if h:
        cell.font = BOLD

mkt_cols = [
    "Name",
    "Total Ret YTD (Daily) USD",
    "Total Ret 1 Yr (Daily) USD",
    "Total Ret Annlzd 3 Yr (Daily) USD",
    "Total Ret Annlzd 5 Yr (Daily) USD",
    "Total Ret Annlzd 10 Yr (Daily) USD",
    "P/E Ratio (TTM) (Long)",
]
for ri, (_, row) in enumerate(df_market[mkt_cols].iterrows(), 3):
    ws_idx.cell(row=ri, column=2, value=row["Name"])
    for ci, col in enumerate(mkt_cols[1:], 3):
        ws_idx.cell(row=ri, column=ci, value=row[col])

# Hoja Factores
ws_f = wb.create_sheet("Factores")
write_product_sheet(ws_f, COLS_FACTORES, dfs["Factores"], header_row=4)

# Hoja Temáticos
ws_t = wb.create_sheet("Temáticos")
tematicos_merges = [
    (7,  10, "Performance"),
    (11, 13, "Performance ALPHA"),
    (14, 19, "Performance vs benchmark"),
]
write_product_sheet(ws_t, COLS_TEMATICOS, dfs["Tematicos"], header_row=3,
                    merges=tematicos_merges)

# Hoja AlphaDex Global International
ws_a = wb.create_sheet("AlphaDex Global International")
alphadex_merges = [(7, 19, "Performance")]
write_product_sheet(ws_a, COLS_ALPHADEX, dfs["AlphaDex"], header_row=3,
                    merges=alphadex_merges)

# Hoja Global International
ws_g = wb.create_sheet("Global International")
write_product_sheet(ws_g, COLS_ALPHADEX, dfs["Global"], header_row=3,
                    merges=alphadex_merges)

# ----- Guardar -----
wb.save(OUTPUT)

print(f"\nArchivo guardado: {OUTPUT}")
print(f"  Indices:                 {len(df_market)} índices")
print(f"  Factores:                {len(dfs['Factores'])} tickers")
print(f"  Temáticos:               {len(dfs['Tematicos'])} tickers")
print(f"  AlphaDex Global Int:     {len(dfs['AlphaDex'])} tickers")
print(f"  Global International:    {len(dfs['Global'])} tickers")

print()
print("Pipeline completo.")
