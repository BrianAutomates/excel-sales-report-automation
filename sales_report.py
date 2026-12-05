import openpyxl

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Weekly Sales"

ws.append(["Region", "Product", "Units Sold", "Revenue ($)"])
rows = [
    ["Northeast", "Automation Setup", 4, 1200],
    ["Midwest", "Monthly Retainer", 3, 900],
    ["West", "Dashboard Audit", 5, 1500],
]
for row in rows:
    ws.append(row)

ws["A6"] = "Total Revenue"
ws["D6"] = "=SUM(D2:D4)"

wb.save("sample_sales_report.xlsx")
print("Saved sample_sales_report.xlsx")