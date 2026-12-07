# Automated Excel Sales Report Generator

Reads raw sales rows (`Date`, `Region`, `Product`, `Units`, `Unit_Price`) from an Excel file and automatically generates a formatted **Executive Summary** workbook with totals by region and by product.

## How to Run
1. Place your input Excel file as `raw_sales_data.xlsx` in this folder (or run once to generate sample data).
2. Run `python3 sales_report.py`.
3. Open `sales_report_output.xlsx` to view the formatted report.