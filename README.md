# Multi-File Sales Consolidation & Exception Audit Tool

Automates merging multiple Excel sales files into a single standardized workbook while separating clean transactions from data issues (duplicates, zero/negative quantities, or invalid prices) for quick review.

## Business Problem Solved
- Eliminates manual copy-pasting across multiple `.xlsx` files in `raw_data/`
- Tracks the `Source_File` for every row for full auditability
- Catches anomalies early in a dedicated **`Flagged_Issues`** tab before reporting or billing

## Output Workbook (`sales_report_output.xlsx`)
- **`Executive_Summary`**: Rollup of rows, units, and revenue
- **`Cleaned_Data`**: Validated, deduplicated records with calculated `Total_Sales`
- **`Flagged_Issues`**: Rows requiring human review, complete with a `Flag_Reason` column

## How to Run
1. Place `.xlsx` files inside the `raw_data/` folder.
2. Run:
   ```bash
   python3 sales_report.py
## Second Portfolio Workflow: Two-Sheet Reconciliation
See [`reconciliation_tool/README.md`](reconciliation_tool/README.md) for the automated **Orders vs. Invoices** reconciliation and variance audit tool (`reconcile.py`).

## Second Portfolio Workflow: Two-Sheet Reconciliation
See [`reconciliation_tool/README.md`](reconciliation_tool/README.md) for the automated **Orders vs. Invoices** reconciliation and variance audit tool (`reconcile.py`).
