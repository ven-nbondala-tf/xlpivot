"""Use an Excel table as the source. The pivot then follows the table when it grows.

Run:  python examples/excel_table_source.py
Writes table_source.xlsx in the current folder.
"""

import openpyxl
from openpyxl.worksheet.table import Table

import xlpivot

wb = openpyxl.Workbook()
data = wb.active
data.title = "Data"
data.append(["Region", "Product", "Revenue"])
for row in [
    ("East", "Widget", 100),
    ("East", "Gadget", 150),
    ("West", "Widget", 300),
    ("West", "Gadget", 80),
]:
    data.append(row)
data.add_table(Table(displayName="SalesTable", ref="A1:C5"))

summary = wb.create_sheet("Summary", 0)

# Pass the table name instead of a sheet.
xlpivot.add(
    "SalesTable",
    target=summary["A3"],
    rows=["Region"],
    values={"Revenue": "sum"},
    name="RevenueByRegion",
)

wb.save("table_source.xlsx")
print(xlpivot.check("table_source.xlsx"))
