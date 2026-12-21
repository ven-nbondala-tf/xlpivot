"""Build a sales report from a pandas DataFrame: the data on one sheet, a pivot on another.

Run:  python examples/sales_report_from_dataframe.py
Writes sales_report.xlsx in the current folder.
"""

import pandas as pd

import xlpivot

sales = pd.DataFrame(
    {
        "Region": ["East", "East", "West", "West", "North", "North", "East", "West"],
        "Quarter": ["Q1", "Q2", "Q1", "Q2", "Q1", "Q2", "Q2", "Q1"],
        "Channel": ["Online", "Store", "Online", "Store", "Online", "Store", "Online", "Store"],
        "Revenue": [100, 150, 300, 80, 90, 60, 200, 120],
    }
)

with pd.ExcelWriter("sales_report.xlsx", engine="openpyxl") as writer:
    sales.to_excel(writer, sheet_name="Data", index=False)
    summary = writer.book.create_sheet("Summary", 0)
    xlpivot.add(
        writer.sheets["Data"],
        target=summary["A5"],
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": "sum"},
        filters=["Channel"],
        name="RevenueByRegion",
    )

print(xlpivot.check("sales_report.xlsx"))
