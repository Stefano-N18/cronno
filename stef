"""
Limpieza del archivo de colocaciones (versión Python del script en R).
Requisitos: pip install pandas openpyxl
"""
import re
import pandas as pd

# ==== CONFIG ====
INPUT_CSV = r"T:\Finanzas & ALM\Modelo Financiero\2026\11. Noviembre\ColocacionxCuota_112026.csv"
OUTPUT_XLSX = r"T:\Finanzas & ALM\Modelo Financiero\2026\11. Noviembre\Data_Colocaciones_Nov.xlsx"
DELIM = "|"          # revisar: el comentario original decía punto y coma (;)
ENCODING = "utf-8"   # si da error de decodificación, probar "latin-1"

GROUP_COMERCIAL = ["Banca Comercial", "Banca Institucional", "Banca Negocios Inmobiliarios"]
GROUP_CORPORATIVA = ["Banca Corporativa", "Instituciones Financieras"]
RENAME_MAP = {"Red de Agencias": "Banca Retail"}


# ==== 1) LEER CSV ====
# Todo como texto primero (igual que readr: solo "" y "NA" se tratan como vacío)
df = pd.read_csv(
    INPUT_CSV, sep=DELIM, dtype=str, encoding=ENCODING,
    keep_default_na=False, na_values=["", "NA"],
)

# ==== 2) SEPARAR COLUMNAS QUE CONTENGAN "|" ====
cols_with_pipe = [c for c in df.columns if df[c].str.contains("|", regex=False, na=False).any()]
for cn in cols_with_pipe:
    max_parts = int(df[cn].str.count(r"\|").max()) + 1
    parts = df[cn].str.split("|", n=max_parts - 1, expand=True)
    parts.columns = [f"{cn}_{i}" for i in range(1, parts.shape[1] + 1)]
    pos = df.columns.get_loc(cn)
    df = pd.concat([df.iloc[:, :pos], parts, df.iloc[:, pos + 1:]], axis=1)

# ==== 3) LIMPIAR ESPACIOS ====
def clean_string(s: pd.Series) -> pd.Series:
    s = s.str.replace(r"\s+", " ", regex=True).str.strip()
    return s.replace("", pd.NA)

df_clean = df.apply(lambda s: s if pd.api.types.is_numeric_dtype(s) else clean_string(s.astype("string")))
df_clean = df_clean.dropna(how="all")                      # filas totalmente vacías
df_clean.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df_clean.columns]

# Convertir a número las columnas que son 100% numéricas (equivale a la inferencia de readr)
for c in df_clean.columns:
    conv = pd.to_numeric(df_clean[c], errors="coerce")
    if df_clean[c].notna().any() and conv.notna().sum() == df_clean[c].notna().sum():
        df_clean[c] = conv

# ==== 3b) NUEVAS COLUMNAS NUMÉRICAS ====
for c in ["PPCAPTOTAL", "TASAPROMTT", "TASAPROTEA"]:
    df_clean[c] = pd.to_numeric(df_clean[c], errors="coerce")
df_clean["TTPROD"] = df_clean["PPCAPTOTAL"] * df_clean["TASAPROMTT"]
df_clean["TEA_PROD"] = df_clean["PPCAPTOTAL"] * df_clean["TASAPROTEA"]

# ==== 3c) FECHAPAG (YYYYMM) -> fin de mes ====
fecha = pd.to_numeric(df_clean["FECHAPAG"], errors="coerce")
year, month = fecha // 100, fecha % 100
valid = fecha.notna() & month.between(1, 12)
txt = (year.where(valid).astype("Int64").astype("string") + "-"
       + month.where(valid).astype("Int64").astype("string") + "-01")
first_day = pd.to_datetime(txt, format="%Y-%m-%d", errors="coerce")
df_clean["DATE_EOM"] = first_day + pd.offsets.MonthEnd(0)
df_clean = df_clean.drop(columns=["FECHAPAG"])

# ==== 3d) ELIMINAR / RENOMBRAR / NORMALIZAR MONEDA ====
df_clean = df_clean.drop(columns=["SUMAPROT", "SUMAPROD"])
df_clean["MOSIGN"] = df_clean["MOSIGN"].str.strip().replace({"S/": "PEN", "US$": "USD"})
df_clean = df_clean.rename(columns={"PPCAPTOTAL": "IMPORTE", "MOSIGN": "CCY", "FLIADSC": "PRODUCT"})


# ==== 4) ARMAR HOJAS ====
def sanitize_sheet_name(x) -> str:
    x = re.sub(r"[\[\]\*:/\\\?]", "_", str(x))
    x = re.sub(r"\s+", " ", x).strip()[:31]
    return x or "NA"

sheets = {"Cleaned_Data": df_clean}
sheet_counts = [{"Sheet": "Cleaned_Data", "Rows": len(df_clean), "Notes": "Total rows in data"}]
used_names = {"cleaned_data"}  # Excel no distingue mayúsculas en nombres de hoja

def add_sheet(name, data, note):
    sheets[name] = data
    used_names.add(name.lower())
    sheet_counts.append({"Sheet": name, "Rows": len(data), "Notes": note})

seg = df_clean["V2T06NOM"]

d = df_clean[seg.isin(GROUP_COMERCIAL)]
if len(d):
    add_sheet("Banca Comercial", d, "Grouped: Comercial + Institucional + Negocios Inmobiliarios")

d = df_clean[seg.isin(GROUP_CORPORATIVA)]
if len(d):
    add_sheet("Banca Corporativa", d, "Grouped: Corporativa + Instituciones Financieras")

d = df_clean[seg == "Red de Agencias"]
if len(d):
    add_sheet("Banca Retail", d, "Renamed from: Red de Agencias")

excluded = set(GROUP_COMERCIAL) | set(GROUP_CORPORATIVA) | set(RENAME_MAP)
others = sorted(v for v in seg.dropna().unique() if v not in excluded)
for val in others:
    d = df_clean[seg == val]
    if d.empty:
        continue
    base = sanitize_sheet_name(val)
    name, counter = base, 2
    while name.lower() in used_names:
        suffix = f" ({counter})"
        name = base[: 31 - len(suffix)] + suffix
        counter += 1
    add_sheet(name, d, f"Value: {val}")

# ==== 4c) HOJA CONTROL ====
sheet_counts = pd.DataFrame(sheet_counts)
total_clean = len(df_clean)
detail_counts = sheet_counts[sheet_counts["Sheet"] != "Cleaned_Data"]
sum_sheets = int(detail_counts["Rows"].sum())
na_rows = int(seg.isna().sum())
ok_flag = (sum_sheets + na_rows) == total_clean
diff_val = total_clean - (sum_sheets + na_rows)

total_clean_importe = df_clean["IMPORTE"].sum()
sum_sheets_importe = df_clean.loc[seg.notna(), "IMPORTE"].sum()
importe_na_rows = df_clean.loc[seg.isna(), "IMPORTE"].sum()
ok_importe = abs((sum_sheets_importe + importe_na_rows) - total_clean_importe) < 1e-8
diff_importe = total_clean_importe - (sum_sheets_importe + importe_na_rows)

control_df = pd.concat([
    pd.DataFrame([{"Sheet": "Cleaned_Data (TOTAL)", "Rows": total_clean, "Notes": "Total rows in data"}]),
    detail_counts,
    pd.DataFrame([
        {"Sheet": "", "Rows": None, "Notes": ""},
        {"Sheet": "Sum of data sheets", "Rows": sum_sheets, "Notes": "Sum of group/individual sheets (excludes NA)"},
        {"Sheet": "NA rows in V2T06NOM", "Rows": na_rows, "Notes": "NA rows not written to sheets"},
        {"Sheet": "Validation: SumSheets + NA", "Rows": sum_sheets + na_rows,
         "Notes": "OK - matches Cleaned_Data total" if ok_flag else f"Mismatch by {diff_val}"},
    ]),
], ignore_index=True)

ccy_summary = (
    df_clean.assign(CCY=df_clean["CCY"].str.strip().str.upper())
    .groupby("CCY", dropna=False)
    .agg(Rows=("IMPORTE", "size"), Total_IMPORTE=("IMPORTE", "sum"))
    .reset_index()
    .sort_values("CCY")
)

balances = pd.DataFrame({
    "Metric": [
        "Total rows (Cleaned_Data)", "Rows in detail sheets", "Rows with NA V2T06NOM",
        "Row balance OK?", "Row difference", "Total IMPORTE (Cleaned_Data)",
        "IMPORTE in detail sheets", "IMPORTE in NA V2T06NOM rows",
        "IMPORTE balance OK?", "IMPORTE difference",
    ],
    "Value": [
        total_clean, sum_sheets, na_rows, "OK" if ok_flag else "NOT OK", diff_val,
        total_clean_importe, sum_sheets_importe, importe_na_rows,
        "OK" if ok_importe else "NOT OK", diff_importe,
    ],
})

# ==== 5) ESCRIBIR EXCEL ====
with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl",
                    date_format="YYYY-MM-DD", datetime_format="YYYY-MM-DD") as writer:
    for name, data in sheets.items():
        data.to_excel(writer, sheet_name=name, index=False)

    # Control: tres bloques separados por 2 filas en blanco
    row_b = len(balances) + 3
    row_c = row_b + len(control_df) + 3
    balances.to_excel(writer, sheet_name="Control", index=False, startrow=0)
    control_df.to_excel(writer, sheet_name="Control", index=False, startrow=row_b)
    ccy_summary.to_excel(writer, sheet_name="Control", index=False, startrow=row_c)

print(f"Done. Wrote cleaned data, grouped sheets and Control summary to: {OUTPUT_XLSX}")
