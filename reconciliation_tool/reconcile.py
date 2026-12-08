from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "orders_vs_invoices.xlsx"
OUTPUT_FILE = BASE_DIR / "reconciliation_report.xlsx"

if not INPUT_FILE.exists():
    raise FileNotFoundError(f"Missing input workbook: {INPUT_FILE}")

orders_df = pd.read_excel(INPUT_FILE, sheet_name="Orders")
invoices_df = pd.read_excel(INPUT_FILE, sheet_name="Invoices")

orders_df.columns = [str(c).strip().replace(" ", "_") for c in orders_df.columns]
invoices_df.columns = [str(c).strip().replace(" ", "_") for c in invoices_df.columns]

orders_df["Order_ID"] = orders_df["Order_ID"].astype(str).str.strip()
invoices_df["Order_ID"] = invoices_df["Order_ID"].astype(str).str.strip()
orders_df["Order_Amount"] = pd.to_numeric(orders_df["Order_Amount"], errors="coerce")
invoices_df["Invoice_Amount"] = pd.to_numeric(invoices_df["Invoice_Amount"], errors="coerce")

dup_orders = orders_df[orders_df.duplicated(subset=["Order_ID"], keep="first")].copy()
dup_invoices = invoices_df[invoices_df.duplicated(subset=["Order_ID"], keep="first")].copy()

orders_unique = orders_df.drop_duplicates(subset=["Order_ID"], keep="first")
invoices_unique = invoices_df.drop_duplicates(subset=["Order_ID"], keep="first")

merged = pd.merge(
    orders_unique,
    invoices_unique,
    on="Order_ID",
    how="outer",
    indicator=True,
)
merged["Variance"] = merged["Invoice_Amount"].fillna(0) - merged["Order_Amount"].fillna(0)

matched_df = merged[
    (merged["_merge"] == "both") & (merged["Variance"].abs() <= 0.01)
].copy()
matched_df["Status"] = "Matched"

mismatches = []
for _, row in merged.iterrows():
    if row["_merge"] == "left_only":
        mismatches.append({
            "Order_ID": row["Order_ID"],
            "Customer": row.get("Customer", ""),
            "Invoice_ID": "",
            "Order_Amount": row["Order_Amount"],
            "Invoice_Amount": row["Invoice_Amount"],
            "Variance": row["Variance"],
            "Issue_Type": "Missing Invoice",
        })
    elif row["_merge"] == "right_only":
        mismatches.append({
            "Order_ID": row["Order_ID"],
            "Customer": row.get("Customer", ""),
            "Invoice_ID": row.get("Invoice_ID", ""),
            "Order_Amount": row["Order_Amount"],
            "Invoice_Amount": row["Invoice_Amount"],
            "Variance": row["Variance"],
            "Issue_Type": "Invoice Without Order",
        })
    elif abs(row["Variance"]) > 0.01:
        mismatches.append({
            "Order_ID": row["Order_ID"],
            "Customer": row.get("Customer", ""),
            "Invoice_ID": row.get("Invoice_ID", ""),
            "Order_Amount": row["Order_Amount"],
            "Invoice_Amount": row["Invoice_Amount"],
            "Variance": row["Variance"],
            "Issue_Type": "Amount Mismatch",
        })

for _, row in dup_orders.iterrows():
    mismatches.append({
        "Order_ID": row["Order_ID"],
        "Customer": row.get("Customer", ""),
        "Invoice_ID": "",
        "Order_Amount": row["Order_Amount"],
        "Invoice_Amount": None,
        "Variance": 0.0,
        "Issue_Type": "Duplicate Order_ID",
    })

for _, row in dup_invoices.iterrows():
    mismatches.append({
        "Order_ID": row["Order_ID"],
        "Customer": "",
        "Invoice_ID": row.get("Invoice_ID", ""),
        "Order_Amount": None,
        "Invoice_Amount": row["Invoice_Amount"],
        "Variance": 0.0,
        "Issue_Type": "Duplicate Order_ID in Invoices",
    })

discrepancies_df = pd.DataFrame(mismatches)

summary_df = pd.DataFrame([
    {"Metric": "Total Orders Rows", "Value": len(orders_df)},
    {"Metric": "Total Invoices Rows", "Value": len(invoices_df)},
    {"Metric": "Matched Orders", "Value": len(matched_df)},
    {"Metric": "Discrepancies Flagged", "Value": len(discrepancies_df)},
    {"Metric": "Net Variance (Invoice - Order)", "Value": round(float(merged["Variance"].sum()), 2)},
])

clean_cols = [
    c for c in ["Order_ID", "Customer", "Invoice_ID", "Order_Amount", "Invoice_Amount", "Variance", "Status"]
    if c in matched_df.columns
]
matched_out = matched_df[clean_cols] if not matched_df.empty else matched_df

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    matched_out.to_excel(writer, sheet_name="Matched", index=False)
    discrepancies_df.to_excel(writer, sheet_name="Discrepancies", index=False)

    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    amber_fill = PatternFill(start_color="9C6500", end_color="9C6500", fill_type="solid")
    white_bold = Font(color="FFFFFF", bold=True)

    for sheet_name, ws in writer.sheets.items():
        fill = amber_fill if sheet_name == "Discrepancies" else navy_fill
        for cell in ws[1]:
            cell.fill = fill
            cell.font = white_bold
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

print(f"Done. Generated {OUTPUT_FILE.name} with {len(discrepancies_df)} flagged discrepancies.")
