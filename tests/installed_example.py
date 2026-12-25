"""Run from the installed wheel in a clean environment: build a pivot, check it, refresh it."""

import tempfile
from pathlib import Path

import openpyxl
import pandas

import xlpivot

folder = Path(tempfile.mkdtemp())
wb = openpyxl.Workbook()
data = wb.active
data.title = "Data"
data.append(["Region", "Quarter", "Revenue"])
for row in [["East", "Q1", 100], ["West", "Q1", 80], ["East", "Q2", 120]]:
    data.append(row)
summary = wb.create_sheet("Summary")
xlpivot.add(
    data,
    target=summary["A3"],
    rows=["Region"],
    columns=["Quarter"],
    values={"Revenue": "sum"},
    sort={"Region": "descending"},
    name="Sales",
)
path = folder / "sales.xlsx"
xlpivot.save(wb, path)
assert xlpivot.check(path).ok
data.append(["North", "Q1", 50])
wb.save(path)
assert xlpivot.refresh(path).ok and xlpivot.check(path).ok
xlpivot.from_dataframe(
    pandas.DataFrame({"R": ["a", "b"], "V": [1, 2]}),
    folder / "f.xlsx",
    rows=["R"],
    values={"V": "sum"},
)
assert xlpivot.check(folder / "f.xlsx").ok
print("installed example ok", xlpivot.__version__)
