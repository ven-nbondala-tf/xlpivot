"""Put several pivots on one source. They share one cache, so the file stays small.

Run:  python examples/several_pivots_one_source.py
Writes several_pivots.xlsx in the current folder.
"""

import openpyxl

import xlpivot

wb = openpyxl.Workbook()
data = wb.active
data.title = "Data"
data.append(["Region", "Quarter", "Product", "Revenue", "Units"])
for row in [
    ("East", "Q1", "Widget", 100, 10),
    ("East", "Q2", "Gadget", 150, 12),
    ("West", "Q1", "Widget", 300, 20),
    ("West", "Q2", "Gadget", 80, 6),
    ("North", "Q1", "Gadget", 90, 7),
    ("North", "Q2", "Widget", 60, 5),
]:
    data.append(row)

summary = wb.create_sheet("Summary", 0)

# Add every pivot before the source changes. Each one reads the same cache.
xlpivot.add(data, target=summary["A3"], rows=["Region"], values={"Revenue": "sum"}, name="ByRegion")
xlpivot.add(data, target=summary["E3"], rows=["Quarter"], values={"Units": "sum"}, name="ByQuarter")
xlpivot.add(
    data,
    target=summary["H3"],
    rows=["Product"],
    values={"Revenue": "average"},
    name="AverageByProduct",
)
xlpivot.add(
    data,
    target=summary["K3"],
    rows=["Region"],
    columns=["Quarter"],
    values={"Revenue": "max"},
    name="BestByRegionAndQuarter",
)

wb.save("several_pivots.xlsx")
print(xlpivot.check("several_pivots.xlsx"))
