# Two-Sheet Reconciliation & Variance Audit Tool

Automates matching two Excel sheets (such as **Orders** vs. **Invoices** or **Payouts** vs. **Ledger**) by key ID, calculates dollar variances, flags duplicates, missing items, and mismatches, and outputs an audit-ready workbook.

## Business Problem Solved
- Replaces slow, error-prone manual `VLOOKUP` / `XLOOKUP` comparisons across two sheets
- Catches missing invoices, unbilled orders, duplicate IDs, and amount variances before close or billing
- Separates clean matches from exceptions so finance and operations teams review only flagged items

## Output Workbook (`reconciliation_report.xlsx`)
- **`Summary`**: Total rows per sheet, matched orders, discrepancy count, and net variance
- **`Matched`**: Reconciled records within tolerance (`Variance` and `Status`)
- **`Discrepancies`**: Flagged exceptions with `Issue_Type` and `Variance` for fast review

## How to Run
1. Place your input workbook at `reconciliation_tool/orders_vs_invoices.xlsx` with `Orders` and `Invoices` sheets.
2. Run:
   ```bash
   python3 reconciliation_tool/reconcile.py
