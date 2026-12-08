from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "raw_data"
OUTPUT_FILE = BASE_DIR / "sales_report_output.xlsx"

excel_files = sorted(
    f for f in INPUT_DIR.glob("*.xlsx") if not f.name.startswith("~$")
)
if not excel_files:
    raise FileNotFoundError(f"No .xlsx files found in {INPUT_DIR}")

frames = []
for file_path in excel_files:
    df_file = pd.read_excel(file_path)
    df_file["Source_File"] = file_path.name
    frames.append(df_file)

df = pd.concat(frames, ignore_index=True)
df.columns = [str(col).strip().replace(" ", "_") for col in df.columns]

for text_col in ["Region", "Product", "Sales_Rep"]:
    if text_col in df.columns:
        df[text_col] = df[text_col].astype(str).str.strip().str.title()

df["Units"] = pd.to_numeric(df["Units"], errors="coerce")
df["Unit_Price"] = pd.to_numeric(df["Unit_Price"], errors="coerce")

data_cols = [c for c in df.columns if c != "Source_File"]
is_dup = df.duplicated(subset=data_cols, keep="first")
bad_num = (
    df["Units"].isna()
    | df["Unit_Price"].isna()
    | (df["Units"] <= 0)
    | (df["Unit_Price"] <= 0)
)

flagged_df = df[is_dup | bad_num].copy()
if not flagged_df.empty:
    reasons = []
    for idx, row in flagged_df.iterrows():
        notes = []
        if is_dup.loc[idx]:
            notes.append("Duplicate row")
        if pd.isna(row["Units"]) or row["Units"] <= 0:
            notes.append("Units <= 0 or missing")
        if pd.isna(row["Unit_Price"]) or row["Unit_Price"] <= 0:
            notes.append("Unit_Price <= 0 or missing")
        reasons.append("; ".join(notes))
    flagged_df["Flag_Reason"] = reasons

clean_df = df[~(is_dup | bad_num)].copy()
clean_df["Total_Sales"] = clean_df["Units"] * clean_df["Unit_Price"]

group_col = "Product" if "Product" in clean_df.columns else None
if group_col and not clean_df.empty:
    summary_df = (
        clean_df.groupby(group_col, as_index=False)
        .agg(
            Rows=("Total_Sales", "count"),
            Total_Units=("Units", "sum"),
            Revenue=("Total_Sales", "sum"),
        )
        .sort_values(by="Revenue", ascending=False)
    )
else:
    summary_df = pd.DataFrame(
        {
            "Rows": [len(clean_df)],
            "Total_Units": [clean_df["Units"].sum()],
            "Revenue": [clean_df["Total_Sales"].sum()],
        }
    )

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Executive_Summary", index=False)
    clean_df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    flagged_df.to_excel(writer, sheet_name="Flagged_Issues", index=False)

    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    red_fill = PatternFill(start_color="9C0006", end_color="9C0006", fill_type="solid")
    white_bold = Font(color="FFFFFF", bold=True)

    for sheet_name, ws in writer.sheets.items():
        fill = red_fill if sheet_name == "Flagged_Issues" else navy_fill
        for cell in ws[1]:
            cell.fill = fill
            cell.font = white_bold
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

print(f"Done. Merged {len(excel_files)} files -> {OUTPUT_FILE.name}")