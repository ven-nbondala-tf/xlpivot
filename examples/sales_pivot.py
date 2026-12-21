"""Build a small workbook with two pivots, save it, and check it.

Run:  python examples/sales_pivot.py
"""

import openpyxl

import xlpivot

wb = openpyxl.Workbook()
data = wb.active
data.title = "Data"
data.append(["Region", "Quarter", "Channel", "Revenue", "Units"])
for row in [
    ("East", "Q1", "Online", 100, 10),
    ("East", "Q2", "Store", 150, 12),
    ("West", "Q1", "Online", 300, 20),
    ("West", "Q2", "Store", 80, 6),
    ("North", "Q1", "Online", 90, 7),
    ("North", "Q2", "Store", 60, 5),
]:
    data.append(row)

summary = wb.create_sheet("Summary", 0)

xlpivot.add(
    data,
    target=summary["A5"],
    rows=["Region"],
    columns=["Quarter"],
    values={"Revenue": "sum"},
    filters=["Channel"],
    name="RevenueByRegion",
)
xlpivot.add(
    data,
    target=summary["H3"],
    rows=["Region"],
    values={"Revenue": "sum", "Units": "sum"},
    name="TotalsByRegion",
)

wb.save("sales.xlsx")
print(xlpivot.check("sales.xlsx"))
