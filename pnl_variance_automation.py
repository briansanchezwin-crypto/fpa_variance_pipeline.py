import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

# ==============================================================================
# 1. CHANGE THESE TWO THINGS TO MATCH YOUR PORTAL EXPORT
# ==============================================================================
INPUT_FILE = "portal_data.xlsx"

COLUMN_MAP = {
    "Month": "Month",
    "OP1_Rev ($M)": "OP1_Rev ($M)",
    "OP2_Rev ($M)": "OP2_Rev ($M)",
    "Actual_Rev ($M)": "Actual_Rev ($M)",
    "COGS ($M)": "COGS ($M)",
    "OPEX ($M)": "OPEX ($M)",
}
# ==============================================================================

# --- 2. AUTO-DETECT THE RIGHT TAB & LOAD DATA ---
expected_cols = [
    "Month",
    "OP1_Rev ($M)",
    "OP2_Rev ($M)",
    "Actual_Rev ($M)",
    "COGS ($M)",
    "OPEX ($M)",
]

excel_file = pd.ExcelFile(INPUT_FILE)
df = None

for sheet in excel_file.sheet_names:
  temp_df = excel_file.parse(sheet).rename(columns=COLUMN_MAP)
  if all(col in temp_df.columns for col in expected_cols):
    df = temp_df[expected_cols].copy()
    print(f"Loaded data from tab: '{sheet}'")
    break

if df is None:
  raise ValueError(
      f"Could not find required columns {expected_cols} on any tab in"
      f" '{INPUT_FILE}'. Tabs checked: {excel_file.sheet_names}"
  )

# Drop blank rows & remove any pre-existing "Total" rows so numbers don't double
df = df.dropna(subset=["Month"])
df = df[
    ~df["Month"]
    .astype(str)
    .str.strip()
    .str.lower()
    .isin(["total", "fy total", "grand total", "ytd total"])
]


def clean_currency(series):
  s = series.fillna(0).astype(str).str.strip()
  s = s.replace({"-": "0", "--": "0", "": "0", "nan": "0", "None": "0"})
  is_neg = s.str.startswith("(") & s.str.endswith(")")
  s = s.str.replace(r"[\$,\(\)]", "", regex=True).str.strip()
  vals = pd.to_numeric(s, errors="coerce").fillna(0.0)
  return np.where(is_neg, -vals, vals)


num_cols = [
    "OP1_Rev ($M)",
    "OP2_Rev ($M)",
    "Actual_Rev ($M)",
    "COGS ($M)",
    "OPEX ($M)",
]
for col in num_cols:
  df[col] = clean_currency(df[col])


def safe_pct(num, denom):
  return np.where(denom != 0, np.round((num / denom) * 100, 2), 0.0)


# --- 3. CORE P&L, VERTICAL & VARIANCE KPIs ---
df["Var vs OP1 ($M)"] = df["Actual_Rev ($M)"] - df["OP1_Rev ($M)"]
df["Var vs OP1 (%)"] = safe_pct(df["Var vs OP1 ($M)"], df["OP1_Rev ($M)"])
df["Var vs OP2 ($M)"] = df["Actual_Rev ($M)"] - df["OP2_Rev ($M)"]
df["Var vs OP2 (%)"] = safe_pct(df["Var vs OP2 ($M)"], df["OP2_Rev ($M)"])

df["COGS (% of Rev)"] = safe_pct(df["COGS ($M)"], df["Actual_Rev ($M)"])
df["Gross Profit ($M)"] = df["Actual_Rev ($M)"] - df["COGS ($M)"]
df["Gross Margin (%)"] = safe_pct(df["Gross Profit ($M)"], df["Actual_Rev ($M)"])

df["OPEX (% of Rev)"] = safe_pct(df["OPEX ($M)"], df["Actual_Rev ($M)"])
df["Operating Income ($M)"] = df["Gross Profit ($M)"] - df["OPEX ($M)"]
df["Operating Margin (%)"] = safe_pct(
    df["Operating Income ($M)"], df["Actual_Rev ($M)"]
)
df["Revenue MoM (%)"] = (
    df["Actual_Rev ($M)"].pct_change().replace([np.inf, -np.inf], 0).fillna(0)
    * 100
).round(2)

# --- 4. FULL-YEAR TOTAL ROW ---
tot_op1 = df["OP1_Rev ($M)"].sum()
tot_op2 = df["OP2_Rev ($M)"].sum()
tot_act = df["Actual_Rev ($M)"].sum()
tot_cogs = df["COGS ($M)"].sum()
tot_opex = df["OPEX ($M)"].sum()
tot_gp = df["Gross Profit ($M)"].sum()
tot_oi = df["Operating Income ($M)"].sum()

total_row = pd.DataFrame([{
    "Month": "FY Total",
    "OP1_Rev ($M)": tot_op1,
    "OP2_Rev ($M)": tot_op2,
    "Actual_Rev ($M)": tot_act,
    "COGS ($M)": tot_cogs,
    "OPEX ($M)": tot_opex,
    "Var vs OP1 ($M)": tot_act - tot_op1,
    "Var vs OP1 (%)": (
        round(((tot_act - tot_op1) / tot_op1) * 100, 2) if tot_op1 else 0.0
    ),
    "Var vs OP2 ($M)": tot_act - tot_op2,
    "Var vs OP2 (%)": (
        round(((tot_act - tot_op2) / tot_op2) * 100, 2) if tot_op2 else 0.0
    ),
    "COGS (% of Rev)": round((tot_cogs / tot_act) * 100, 2) if tot_act else 0.0,
    "Gross Profit ($M)": tot_gp,
    "Gross Margin (%)": round((tot_gp / tot_act) * 100, 2) if tot_act else 0.0,
    "OPEX (% of Rev)": round((tot_opex / tot_act) * 100, 2) if tot_act else 0.0,
    "Operating Income ($M)": tot_oi,
    "Operating Margin (%)": (
        round((tot_oi / tot_act) * 100, 2) if tot_act else 0.0
    ),
    "Revenue MoM (%)": None,
}])

final_df = pd.concat([df, total_row], ignore_index=True)

# --- 5. EXPORT FORMATTED EXCEL REPORT WITH LIVE FORMULAS ---
output_excel = "amazon_fpa_report.xlsx"
with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
  final_df.to_excel(writer, sheet_name="P&L Variance", index=False)
  ws = writer.sheets["P&L Variance"]

  header_fill = PatternFill(
      start_color="232F3E", end_color="232F3E", fill_type="solid"
  )
  for cell in ws[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")

  last_row = ws.max_row
  for r in range(2, last_row + 1):
    ws[f"G{r}"] = f"=D{r}-B{r}"
    ws[f"H{r}"] = f"=IFERROR((G{r}/B{r})*100, 0)"
    ws[f"I{r}"] = f"=D{r}-C{r}"
    ws[f"J{r}"] = f"=IFERROR((I{r}/C{r})*100, 0)"
    ws[f"K{r}"] = f"=IFERROR((E{r}/D{r})*100, 0)"
    ws[f"L{r}"] = f"=D{r}-E{r}"
    ws[f"M{r}"] = f"=IFERROR((L{r}/D{r})*100, 0)"
    ws[f"N{r}"] = f"=IFERROR((F{r}/D{r})*100, 0)"
    ws[f"O{r}"] = f"=L{r}-F{r}"
    ws[f"P{r}"] = f"=IFERROR((O{r}/D{r})*100, 0)"

    if r == last_row:
      for col_let in ["B", "C", "D", "E", "F", "L", "O"]:
        ws[f"{col_let}{r}"] = f"=SUM({col_let}2:{col_let}{last_row-1})"

    for col in ["B", "C", "D", "E", "F", "G", "I", "L", "O"]:
      ws[f"{col}{r}"].number_format = "$#,##0.00"
    for col in ["H", "J", "K", "M", "N", "P", "Q"]:
      if ws[f"{col}{r}"].value is not None:
        ws[f"{col}{r}"].number_format = '0.00"%"'

  total_fill = PatternFill(
      start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"
  )
  for cell in ws[last_row]:
    cell.font = Font(bold=True)
    cell.fill = total_fill

  for col in ws.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    ws.column_dimensions[col[0].column_letter].width = max(max_len + 4, 14)

print(f"Report exported to: {output_excel}")


