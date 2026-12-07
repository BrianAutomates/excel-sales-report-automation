from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "raw_sales_data.xlsx"
OUTPUT_FILE = BASE_DIR / "sales_report_output.xlsx"


def create_sample_data(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    rows = [
        ["Date", "Region", "Product", "Units", "Unit_Price"],
        ["2026-12-01", "Nairobi", "POS Printer", 4, 120.0],
        ["2026-12-01", "Mombasa", "Barcode Scanner", 6, 85.0],
        ["2026-12-02", "Nairobi", "Barcode Scanner", 5, 85.0],
        ["2026-12-02", "Kisumu", "POS Printer", 3, 120.0],
        ["2026-12-03", "Mombasa", "Thermal Paper Roll", 25, 12.0],
        ["2026-12-03", "Nairobi", "Thermal Paper Roll", 30, 12.0],
    ]
    for row in rows:
        ws.append(row)
    wb.save(path)


def build_sales_report(input_path: Path, output_path: Path) -> None:
    if not input_path.exists():
        create_sample_data(input_path)

    src_wb = openpyxl.load_workbook(input_path)
    src_ws = src_wb.active

    totals_by_region = {}
    totals_by_product = {}

    for row in src_ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        _, region, product, units, unit_price = row[:5]
        revenue = float(units) * float(unit_price)
        totals_by_region[region] = totals_by_region.get(region, 0.0) + revenue
        totals_by_product[product] = totals_by_product.get(product, 0.0) + revenue

    out_wb = openpyxl.Workbook()
    summary_ws = out_wb.active
    summary_ws.title = "Executive Summary"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    summary_ws.append(["By Region", "Total Revenue"])
    for cell in summary_ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left")

    for region, amount in sorted(totals_by_region.items()):
        summary_ws.append([region, round(amount, 2)])

    summary_ws.append([])
    summary_ws.append(["By Product", "Total Revenue"])
    prod_header_row = summary_ws.max_row
    for cell in summary_ws[prod_header_row]:
        cell.fill = header_fill
        cell.font = header_font

    for product, amount in sorted(totals_by_product.items()):
        summary_ws.append([product, round(amount, 2)])

    for row in summary_ws.iter_rows(min_row=2, max_row=summary_ws.max_row, min_col=2, max_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "$#,##0.00"

    summary_ws.column_dimensions["A"].width = 24
    summary_ws.column_dimensions["B"].width = 18

    out_wb.save(output_path)
    print(f"Report saved to: {output_path}")


if __name__ == "__main__":
    build_sales_report(INPUT_FILE, OUTPUT_FILE)