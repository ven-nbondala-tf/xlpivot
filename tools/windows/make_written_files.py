"""Writes the Windows check files with xlpivot. Usage: python make_written_files.py OUT_FOLDER (the folder must exist)."""

import csv
import datetime as dt
import random
import sys
import warnings
from decimal import Decimal

import openpyxl
import pandas as pd
from openpyxl.worksheet.table import Table

import xlpivot

warnings.simplefilter("ignore")
OUT = sys.argv[1] if len(sys.argv) > 1 else "written"
manifest = []
random.seed(5)
counter = 0


def source(blanks=False, dates=False, bools=False, sparse=False, spread=False):
    wb = openpyxl.Workbook()
    d = wb.active
    d.title = "Data"
    d.append(["Region", "Quarter", "Channel", "Product", "Day", "Flag", "Revenue", "Units"])
    day0 = dt.datetime(2026, 1, 5)
    regions = ["East", "North", "West", "east"] if blanks else ["East", "North", "West"]
    for _ in range(40):
        rev = random.choice(
            [random.randint(10, 900), round(random.uniform(1, 500), 2), Decimal("12.35")]
        )
        if blanks and random.random() < 0.15:
            rev = None
        quarter = random.choice(["Q1", "Q2", "Q3"])
        if sparse and quarter == "Q3":
            rev = None
        region = None if blanks and random.random() < 0.07 else random.choice(regions)
        day = (
            day0 + dt.timedelta(days=random.randint(0, 3), hours=random.choice([0, 0, 9]))
            if dates
            else day0
        )
        if spread:
            day = day0 + dt.timedelta(
                days=random.randint(0, 900)
            )  # whole days over about 2.5 years
        flag = random.choice([True, False]) if bools else True
        d.append(
            [
                region,
                quarter,
                random.choice(["Online", "Store"]),
                random.choice(["Gadget", "Widget", "Gizmo"]),
                day,
                flag,
                rev,
                random.randint(1, 30),
            ]
        )
    for r in range(2, 42):
        d.cell(r, 5).number_format = "yyyy-mm-dd"
    wb.create_sheet("Summary", 0)
    return wb


def name(slug):
    global counter
    counter += 1
    return f"W{counter:02d}-{slug}"


def make(slug, desc, src=None, **kw):
    wb = source(**(src or {}))
    target = "A4" if len(kw.get("filters", [])) > 1 else "A3"
    xlpivot.add(wb["Data"], target=wb["Summary"][target], name="P", **kw)
    file = name(slug) + ".xlsx"
    xlpivot.save(wb, f"{OUT}/{file}")
    manifest.append((file, desc))


S = {"values": {"Revenue": "sum"}}

for lay in ["compact", "outline", "tabular"]:
    make(f"{lay}-one-row", f"{lay}: one row field", layout=lay, rows=["Region"], **S)
    make(
        f"{lay}-two-rows-column",
        f"{lay}: two row fields and a column field",
        layout=lay,
        rows=["Region", "Product"],
        columns=["Quarter"],
        **S,
    )
    make(
        f"{lay}-three-rows-two-values",
        f"{lay}: three row fields, two values with formats",
        layout=lay,
        rows=["Region", "Channel", "Product"],
        values=[("Revenue", "sum", "currency"), ("Units", "sum", "number")],
    )
    make(
        f"{lay}-two-filters",
        f"{lay}: two filters and two column fields",
        layout=lay,
        rows=["Region"],
        columns=["Quarter", "Channel"],
        filters=["Product", "Flag"],
        **S,
    )
    make(
        f"{lay}-subtotals-off-totals-off",
        f"{lay}: no subtotals for Region, no grand totals",
        layout=lay,
        rows=["Region", "Product"],
        columns=["Quarter"],
        subtotals={"Region": False},
        grand_total_row=False,
        grand_total_column=False,
        **S,
    )

make(
    "classic",
    "classic layout, two row fields and a column field",
    classic=True,
    layout="tabular",
    rows=["Region", "Product"],
    columns=["Quarter"],
    **S,
)
make(
    "outline-top-subtotals",
    "outline: subtotals at the top",
    layout="outline",
    subtotal_position="top",
    rows=["Region", "Product"],
    **S,
)
make(
    "tabular-repeat-labels",
    "tabular: repeated item labels",
    layout="tabular",
    repeat_item_labels=True,
    rows=["Region", "Product"],
    **S,
)
make(
    "captions-style",
    "header captions and another pivot style",
    rows=["Region"],
    columns=["Quarter"],
    row_header_caption="Area",
    column_header_caption="Period",
    style="PivotStyleMedium9",
    **S,
)
make(
    "formats",
    "currency in euro, a custom format, two decimals",
    rows=["Region"],
    values=[
        ("Revenue", "sum", "currency"),
        ("Units", "average", '#,##0.0 "u"'),
        ("Revenue", "max", "number2"),
    ],
    currency_symbol="€",
)
make(
    "aggregations",
    "count, average, min and max",
    rows=["Region"],
    values=[("Revenue", "count"), ("Revenue", "average"), ("Revenue", "min"), ("Revenue", "max")],
)
make(
    "sort-by-name",
    "sorted by name, Region descending",
    rows=["Region", "Product"],
    sort={"Region": "descending", "Product": "ascending"},
    **S,
)
make(
    "sort-by-value",
    "sorted by value, largest first",
    rows=["Product"],
    sort_by_value={"Product": "descending"},
    **S,
)
make(
    "blanks",
    "blank cells, mixed case, groups with no numbers for average and max",
    src={"blanks": True},
    rows=["Region"],
    columns=["Quarter"],
    values=[("Revenue", "average"), ("Revenue", "max")],
)
make("date-row", "date row field with times of day", src={"dates": True}, rows=["Day"], **S)
make(
    "date-second-row",
    "date as the second row field",
    src={"dates": True},
    rows=["Region", "Day"],
    **S,
)
make(
    "date-column",
    "date as a column field",
    src={"dates": True},
    rows=["Region"],
    columns=["Day"],
    **S,
)
make(
    "booleans",
    "true/false field as a row field, with count",
    src={"bools": True},
    rows=["Flag", "Region"],
    values={"Units": "count"},
)
make(
    "values-on-rows",
    "values on rows with two row fields and a column field",
    rows=["Region", "Product"],
    columns=["Quarter"],
    values_on_rows=True,
    values={"Revenue": "sum", "Units": "sum"},
)
make(
    "outline-values-on-rows",
    "outline layout with values on rows, two row fields",
    layout="outline",
    rows=["Region", "Product"],
    values_on_rows=True,
    values={"Revenue": "sum", "Units": "sum"},
)
make(
    "grouped-dates",
    "dates grouped by years and months as rows, Region as columns",
    src={"spread": True},
    rows=["Day"],
    columns=["Region"],
    group_dates={"Day": ["years", "months"]},
    **S,
)
make(
    "percent-of-total",
    "show values as percent of grand total",
    rows=["Region"],
    columns=["Quarter"],
    show_values_as={"Revenue": "percent_of_total"},
    **S,
)
make(
    "percent-of-column-row",
    "percent of column and percent of row",
    rows=["Region", "Product"],
    columns=["Quarter"],
    values={"Revenue": "sum", "Units": "sum"},
    show_values_as={"Revenue": "percent_of_column", "Units": "percent_of_row"},
)
make(
    "percent-div0",
    "percent of column with an empty column, so #DIV/0! cells",
    src={"sparse": True},
    rows=["Region"],
    columns=["Quarter"],
    show_values_as={"Revenue": "percent_of_column"},
    **S,
)
make("refresh-on-open", "refresh_on_open=True", rows=["Region"], refresh_on_open=True, **S)

wb = source()
wb["Data"].add_table(Table(displayName="SalesTable", ref="A1:H41"))
xlpivot.add("SalesTable", target=wb["Summary"]["A3"], name="P", rows=["Region"], **S)
file = name("table-source") + ".xlsx"
xlpivot.save(wb, f"{OUT}/{file}")
manifest.append((file, "an Excel table as the source"))

df = pd.DataFrame(
    {
        "Region": ["East", "West", "East", "North"],
        "Amount": [Decimal("10.50"), 20, 30.25, 5],
        "Paid": [True, False, True, True],
    }
)
file = name("from-dataframe") + ".xlsx"
xlpivot.from_dataframe(
    df, f"{OUT}/{file}", rows=["Region"], columns=["Paid"], values={"Amount": ("sum", "currency")}
)
manifest.append((file, "from_dataframe with Decimal values and a true/false column"))

wb = source()
xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P1", rows=["Region"], **S)
xlpivot.add(
    wb["Data"], target=wb["Summary"]["F3"], name="P2", rows=["Product"], values={"Units": "sum"}
)
file = name("two-pivots") + ".xlsx"
xlpivot.save(wb, f"{OUT}/{file}")
manifest.append((file, "two pivots on one sheet"))

wb = source()
xlpivot.add(
    wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], columns=["Quarter"], **S
)
file = name("after-refresh") + ".xlsx"
xlpivot.save(wb, f"{OUT}/{file}")
grown = openpyxl.load_workbook(f"{OUT}/{file}")
grown["Data"].append(["South", "Q4", "Online", "Gadget", dt.datetime(2026, 1, 9), True, 123, 4])
grown.save(f"{OUT}/{file}")
report = xlpivot.refresh(f"{OUT}/{file}")
assert report.ok, report
manifest.append(
    (file, "written by xlpivot.refresh after a row with a new region and quarter was added")
)

with open(f"{OUT}/manifest.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["file", "what it covers"])
    w.writerows(manifest)

for file, _ in manifest:
    c = xlpivot.check(f"{OUT}/{file}")
    if not c.ok:
        print("NOT CURRENT", file, c)
print(len(manifest), "files, xlpivot", xlpivot.__version__)
