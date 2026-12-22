# xlpivot

[![PyPI version](https://img.shields.io/pypi/v/xlpivot.svg)](https://pypi.org/project/xlpivot/)
[![CI](https://github.com/ven-nbondala-tf/xlpivot/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/ven-nbondala-tf/xlpivot/actions/workflows/ci.yml)
[![Python versions](https://img.shields.io/pypi/pyversions/xlpivot.svg)](https://pypi.org/project/xlpivot/)
[![License: Apache-2.0](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](https://github.com/ven-nbondala-tf/xlpivot/blob/main/LICENSE)

Add native, interactive Excel pivot tables to workbooks built with openpyxl.

openpyxl keeps pivot tables in files it edits, but it has no supported way to create one. xlpivot adds that, and writes the numbers into the cells too, so tools that never open Excel still see the real totals.

## Why

openpyxl cannot create a pivot table, and XlsxWriter has no pivot API. The usual alternatives are paid libraries, or driving Excel itself through automation, which needs Excel installed on the machine that builds the file. xlpivot writes the pivot parts directly, so it runs anywhere Python runs, and the file opens in Excel as a normal pivot.

Status: alpha. Tested with Excel 16.110 for Mac (a manual refresh check of every layout), LibreOffice (automated in CI), and Python 3.10 to 3.13. Windows Excel checks are in progress.

## Install

    pip install xlpivot

Requires Python 3.10 to 3.13 and openpyxl 3.1.x.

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
        values={"Revenue": "sum"},       # sum, count, average, min, max; or a list of (field, aggregation) pairs
        filters=["Channel"],             # filters sit above the target: leave one row per filter, plus one empty row
        name="RevenueByRegion",
    )

A field can have two aggregations. Pass `values` as a list of pairs. Here the sum shows dollars and the count shows whole numbers:

    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        rows=["Region"],
        values=[("Revenue", "sum"), ("Revenue", "count")],
        number_format=['"$"#,##0.00', "#,##0"],
        name="RevenueAndCount",
    )

Pass `number_format="#,##0.00"` to use one Excel format for all values, or a list in the same order as `values`. Use `None` in the list to leave a field alone. The format applies to the pivot's value fields and their cells, including totals. It does not change the source or round the stored numbers.

Options: `grand_total_row=False` and `grand_total_column=False` remove the totals, `style="PivotStyleMedium9"` picks a built-in style, and `refresh_on_open=True` makes Excel refresh when the file opens. `refresh_on_open` defaults to `False`: Excel shows the stored values, which match a refresh in our checks, until someone refreshes.

`xlpivot.save(wb, path)` does the same as `wb.save(path)`.

## Read the totals with pandas

A file written by xlpivot read by pandas shows the real totals, because the cells hold them:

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

## Roadmap

No dates, only an order. React with a thumbs-up on the matching issue to move something up, or open a feature request.

**Next**

- [Check every layout in Excel for Windows](https://github.com/ven-nbondala-tf/xlpivot/issues/5) (needed before 1.0)
- [Two row fields together with a column field, or with several value fields](https://github.com/ven-nbondala-tf/xlpivot/issues/6)
- [Sort items by value, or in descending order](https://github.com/ven-nbondala-tf/xlpivot/issues/8)

**Later**

- [Group dates by year, quarter and month](https://github.com/ven-nbondala-tf/xlpivot/issues/9)
- [Three or more row or column fields](https://github.com/ven-nbondala-tf/xlpivot/issues/10)
- ["Show values as", such as % of grand total](https://github.com/ven-nbondala-tf/xlpivot/issues/11)
- [True/false values and times in the source](https://github.com/ven-nbondala-tf/xlpivot/issues/12)
- [Tabular and outline layouts](https://github.com/ven-nbondala-tf/xlpivot/issues/13)

**Before 1.0**

- A stable API, with no breaking changes after 1.0
- Every supported layout checked in Excel for Mac and Windows

**Not planned**

- .xls and .xlsb files
- OLAP and Data Model sources

## Contributing

Bug reports and pull requests are welcome. See [CONTRIBUTING.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/CONTRIBUTING.md). A new pivot layout needs a golden file saved by Excel, so open an issue first to agree on the layout.

## Reporting a problem

Open an issue and include:

- the Excel version and platform (for example Excel 16.110 for Mac, or Excel for Windows)
- the xlpivot and openpyxl versions (`pip show xlpivot openpyxl`)
- the exact error, or the exact words of Excel's repair message
- a small file that shows the problem, with no private data

For a security problem, see [SECURITY.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/SECURITY.md) and do not open a public issue.

## Development

    python -m venv .venv
    .venv/bin/pip install -e ".[dev]"
    .venv/bin/pytest

## License

Apache 2.0.
