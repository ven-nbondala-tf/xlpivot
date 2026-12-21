# xlpivot

Add native, interactive Excel pivot tables to workbooks built with openpyxl.

Status: pre-alpha. The core library works. It is not released.

Each pivot is written twice:

1. As a real pivot definition, so Excel users get a working, interactive pivot table.
2. As plain cell values computed in Python, so pandas, Spark, Google Sheets or any other reader sees the real totals without opening Excel first.

## Use

    import openpyxl, xlpivot

    wb = openpyxl.load_workbook("sales.xlsx")
    xlpivot.add(
        wb["Data"],                      # a worksheet, "Data!A1:F13", or an Excel table name
        target=wb["Summary"]["A5"],      # top-left cell of the pivot
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": "sum"},       # sum, count, average, min, max
        filters=["Channel"],             # optional filter field, shown above the pivot
        name="RevenueByRegion",
    )
    wb.save("sales.xlsx")

    print(xlpivot.check("sales.xlsx"))   # lists pivots, compares stored values with the source

Put the target at least two rows down when you use a filter, because the filter sits above the pivot.

Totals can be turned off with `grand_total_row=False` and `grand_total_column=False`. Choose a built-in style with `style="PivotStyleMedium9"`.

xlpivot raises `UnsupportedPivotFeature` for anything it does not write yet. See `docs/LIMITS.md`. A runnable example is in `examples/sales_pivot.py`.

## Development

    python -m venv .venv
    .venv/bin/pip install -e ".[dev]"
    .venv/bin/pytest

Supported Python versions: 3.10 to 3.13.

## License

Apache 2.0.
