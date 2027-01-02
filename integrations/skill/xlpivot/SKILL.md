---
name: xlpivot
description: Build a native, clickable Excel pivot table in an .xlsx file from a CSV, parquet, Excel file, pandas, Polars or Spark DataFrame, without Excel installed, and check that its numbers match the data. Use when the user wants a pivot table in an Excel file, not a pandas summary table.
---

# xlpivot: native Excel pivot tables from code

Use xlpivot when the user wants a real pivot table inside an `.xlsx` file, one they can click, filter and refresh in Excel. If they only want numbers, use pandas. If they want a chart, xlpivot does not write charts.

Install: `pip install xlpivot` (Python 3.10 to 3.13). Extras: `xlpivot[parquet]` for parquet files, `xlpivot[polars]` for Polars, `xlpivot[yaml]` for spec files, `xlpivot[mcp]` for the MCP server.

## One command from a file

```
xlpivot build sales.csv --rows Region --columns Quarter --values Revenue:sum:currency,Units:count -o report.xlsx
```

- Sources: `.csv`, `.parquet`, `.xlsx` (with `--sheet NAME`).
- `--values` is `FIELD:FUNCTION[:FORMAT]` separated by commas. Functions: sum, count, average, min, max. Formats: currency, number, number2, percent, or an Excel format.
- Other options: `--filters`, `--layout compact|outline|tabular|classic`, `--sort Region:desc`, `--sort-by-value Region:desc`, `--group-dates Date:years,months`, `--show-as Revenue:percent_of_total`, `--no-subtotals`, `--no-grand-total-row`, `--refresh-on-open`.
- CSV dates are text. Name date columns with `--parse-dates Date` before grouping or sorting by date.
- Field names are case sensitive. Run `xlpivot build --help` for every option.

## Python

```python
import pandas as pd
import xlpivot

df = pd.read_csv("sales.csv")
xlpivot.from_dataframe(df, "report.xlsx", rows=["Region"], columns=["Quarter"], values={"Revenue": ("sum", "currency")})
```

`from_dataframe` takes pandas and Polars. On Databricks use `xlpivot.from_spark(spark_df, "/Volumes/<catalog>/<schema>/<volume>/report.xlsx", ...)`. A table with more than 1,048,575 rows is refused, so filter or aggregate in Spark first. Column widths are fitted by default (`autofit=False` turns it off). For an existing openpyxl workbook use `xlpivot.add(sheet, target=..., rows=..., values=..., name=...)`.

## Several pivots from DataFrames

Use `xlpivot.build_report` with `{"frame": df}` sources. Do not import helpers from `xlpivot.frame` such as `read_any_frame` or `fill_data_sheet`: they are internal and may change in any release.

```python
import pandas as pd
import xlpivot

sales = pd.read_csv("sales.csv")
xlpivot.build_report(
    {
        "output": "frames.xlsx",
        "sources": {"sales": {"frame": sales}},
        "sheets": [
            {
                "name": "Summary",
                "pivots": [
                    {"source": "sales", "rows": ["Region"], "values": {"Revenue": "sum"}},
                    {"source": "sales", "rows": ["Quarter"], "values": {"Revenue": "sum"}},
                ],
            }
        ],
    },
    base_dir=".",
)
```

## Where the parts of a pivot are

`xlpivot.add` and `xlpivot.build_report` return `PivotInfo` with `location`, `filter_range`, `row_labels`, `values`, `grand_total_row`, `grand_total_column`, `grand_total` and `value_fields` (the data cells of each value field, as ranges on `info.sheet`). Use them for a chart or a formula instead of counting rows.

## Widths for other tables on the sheet

`xlpivot.autofit(ws)` fits the columns of any openpyxl sheet (or `xlpivot.autofit(ws, "A1:D40")` for one range) to what the cells show, with the same rules as the pivot columns. It only widens and returns the columns it widened. Use it for a helper table written next to a pivot, or a chart's data.

## A report with several pivots from files

Put sources, sheets and pivots in a YAML spec and run `xlpivot build report.yml`, or `xlpivot.build_report("report.yml")`. Paths stay inside the spec's folder. Examples are in `examples/reports/` of the repository.

## A dashboard, a chart or a slicer

For a dashboard add a `dashboard:` section to the spec: `title`, `kpis` (`{label, value: "Revenue:sum:currency"}`), `charts` (`{title, type: column|bar|line|pie, rows: Field, values: "Revenue:sum"}` plus options such as `data_labels`, `x_title`, `y_title`, `legend`), `slicers: [Field]`, and `theme: ocean|slate|forest|mono` at the top. Examples are in `examples/dashboards/`. For one chart or slicer on a sheet you build yourself, use `xlpivot.add_chart(ws, info, kind="column", anchor="E3", title="...")` and `xlpivot.add_slicer(ws, info, "Region", anchor="E20")`, where `info` is what `xlpivot.add` returned. `xlpivot check` also compares the KPI tiles with their pivots.

## Always check the result

```
xlpivot check report.xlsx
```

Exit code 0 means every pivot's stored numbers match its source. 1 means a pivot is stale (run `xlpivot refresh report.xlsx`). 2 means an error. `xlpivot build` already runs this check and uses the same exit codes. Report the check result to the user. Never load and save a dashboard with openpyxl, which drops its slicers and charts: rebuild it with `xlpivot build` or use `xlpivot refresh`.

## MCP server

`xlpivot-mcp --root <folder>` gives an assistant three tools: `describe_source`, `build_pivot` and `check`. It works only inside the folder, and never overwrites a file unless `overwrite` is true.

## Limits

- At most 6 row fields, 2 column fields and 10 value fields per pivot, and any number of filter fields. Choose filter values with `filter_values` and hide items with `hide_items`.
- Aggregations: sum, count, average, min, max. No product, no calculated fields.
- Show values as: percent of total, of column or of row only.
- Date grouping: years, quarters, months, in the compact layout. Dates can also be row, column or filter fields without grouping.
- Charts are pivot charts (column, bar, line, pie) of one pivot with one row field. Slicers filter pivots on one cache. No other formulas than the dashboard's KPI tiles, and no styling beyond a built-in pivot style.
- It writes the numbers Excel shows, so the file reads the same before and after Excel refreshes it. `xlpivot check` proves it.
- The full list is in `docs/LIMITS.md`.
