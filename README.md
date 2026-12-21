# xlpivot

[![PyPI version](https://img.shields.io/pypi/v/xlpivot.svg)](https://pypi.org/project/xlpivot/)

Package on PyPI: https://pypi.org/project/xlpivot/

Add native, interactive Excel pivot tables to workbooks built with openpyxl.

openpyxl keeps pivot tables in files it edits, but it has no supported way to create one. xlpivot adds that, and writes the numbers into the cells too, so tools that never open Excel still see the real totals.

Status: alpha. Tested on Excel for Mac (16.110). Windows checks are in progress.

## Install

    pip install xlpivot

Requires Python 3.10+ and openpyxl 3.1+.

## Five-line example

    import openpyxl, xlpivot

    wb = openpyxl.load_workbook("sales.xlsx")          # has a "Data" sheet and a "Summary" sheet
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], rows=["Region"],
                values={"Revenue": "sum"}, name="RevenueByRegion")
    wb.save("sales.xlsx")

Open `sales.xlsx` in Excel. The pivot sits at A3 on the Summary sheet, and the Fields pane works as with any pivot.

A fuller call, with a column field and a filter:

    xlpivot.add(
        wb["Data"],                      # a worksheet, "Data!A1:F13", or an Excel table name
        target=wb["Summary"]["A5"],      # top-left cell of the pivot
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": "sum"},       # sum, count, average, min, max
        filters=["Channel"],             # shown above the pivot, so leave two empty rows
        name="RevenueByRegion",
    )

Options: `grand_total_row=False` and `grand_total_column=False` remove the totals, `style="PivotStyleMedium9"` picks a built-in style, and `refresh_on_open=True` makes Excel refresh when the file opens. `refresh_on_open` defaults to `False`: Excel shows the stored values, which match a refresh in our checks, until someone refreshes.

## Before and after

Without xlpivot, a summary on a sheet is either typed values or formulas you maintain by hand.

[Screenshot to add: the Data sheet with the raw rows]

With xlpivot, the Summary sheet holds a pivot table. It has the numbers already, and Excel users can drag fields, filter and refresh.

[Screenshot to add: the Summary sheet with the pivot and the Fields pane]

The same file read by pandas shows the real totals, because the cells hold them:

    >>> pandas.read_excel("sales.xlsx", sheet_name="Summary", header=None, skiprows=2, usecols="A:B")
                0               1
    0  Row Labels  Sum of Revenue
    1        East             570
    2       North             400
    3        West             800
    4 Grand Total            1770

## What is supported

- Sources: a worksheet's used range, an explicit range, or an Excel table.
- One or two row fields, up to two column fields, one or more value fields, and up to two filter fields. Not every combination is supported yet, see [limits](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/LIMITS.md).
- sum, count, average, min and max.
- Grand totals, which you can turn off.
- Several pivots in one workbook, including several on one source. They share one cache.
- Text, numbers, dates and blanks in the source. A date column works as the only row field or as a column the pivot does not use.

Everything else raises `UnsupportedPivotFeature` with the name of the feature. See [docs/LIMITS.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/LIMITS.md) for the full list.

## Check a file

    report = xlpivot.check("sales.xlsx")
    print(report)

For each pivot, `check` reads the definition, reads the source range, recalculates the pivot, and compares the result with the numbers stored in the cells. A pivot is one of:

- current: the stored numbers equal a fresh calculation
- stale: they differ. The report lists the cells.
- not checked: the pivot uses something xlpivot cannot calculate, such as a hidden item. The report says why.

`report.ok` is true only when every pivot is current. This works on files made by Excel too, as long as the layout is one xlpivot supports.

## Examples

- [examples/sales_report_from_dataframe.py](https://github.com/ven-nbondala-tf/xlpivot/blob/main/examples/sales_report_from_dataframe.py): a report from a pandas DataFrame
- [examples/several_pivots_one_source.py](https://github.com/ven-nbondala-tf/xlpivot/blob/main/examples/several_pivots_one_source.py): four pivots on one source
- [examples/excel_table_source.py](https://github.com/ven-nbondala-tf/xlpivot/blob/main/examples/excel_table_source.py): an Excel table as the source

How it works is in [docs/ARCHITECTURE.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/ARCHITECTURE.md).

## Development

    python -m venv .venv
    .venv/bin/pip install -e ".[dev]"
    .venv/bin/pytest

Supported Python versions: 3.10 to 3.13.

## License

Apache 2.0.
