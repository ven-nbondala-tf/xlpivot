# xlpivot

[![PyPI version](https://img.shields.io/pypi/v/xlpivot.svg)](https://pypi.org/project/xlpivot/)
[![CI](https://github.com/ven-nbondala-tf/xlpivot/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/ven-nbondala-tf/xlpivot/actions/workflows/ci.yml)
[![Python versions](https://img.shields.io/pypi/pyversions/xlpivot.svg)](https://pypi.org/project/xlpivot/)
[![License: Apache-2.0](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](https://github.com/ven-nbondala-tf/xlpivot/blob/main/LICENSE)

Add native, interactive Excel pivot tables to workbooks built with openpyxl.

![A pivot of two years by month with Department and Account rows and two filters, written by xlpivot and opened in Excel for Mac](https://raw.githubusercontent.com/ven-nbondala-tf/xlpivot/main/docs/images/autofit-after.png)

A finished pivot as Excel for Mac opens it: a real pivot table that you can drag, filter and refresh, with the columns already fitted to what they show.

openpyxl keeps pivot tables in files it edits, but it has no supported way to create one. xlpivot adds that, and writes the numbers into the cells too, so tools that never open Excel still see the real totals.

## Why

openpyxl cannot create a pivot table, and XlsxWriter has no pivot API. The usual alternatives are paid libraries, or driving Excel itself through automation, which needs Excel installed on the machine that builds the file. xlpivot writes the pivot parts directly, so it runs anywhere Python runs, and the file opens in Excel as a normal pivot.

Status: beta. Checked in Excel for Mac (16.110) and Excel for Windows (Windows 11 on Arm, build 16.0.20625) before every release, with LibreOffice and Python 3.10 to 3.13 in CI. See [docs/LIMITS.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/LIMITS.md) for what was checked how, and [docs/WINDOWS_CHECK.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/WINDOWS_CHECK.md) for the Windows check. Windows on Arm runs the same Excel for Windows as an x64 PC. Excel on an x64 PC has not been checked separately.

## Install

    pip install xlpivot

Requires Python 3.10 to 3.13 and openpyxl 3.1.x. The core install needs nothing else. Optional extras: `pip install 'xlpivot[parquet]'` to read parquet files, `pip install 'xlpivot[polars]'` to work with Polars DataFrames, `pip install 'xlpivot[yaml]'` to build reports from a spec file, and `pip install 'xlpivot[mcp]'` for the MCP server.

## Quick start without Python code

`xlpivot build` reads a `.csv`, `.parquet` or `.xlsx` file and writes a workbook with the data and one native pivot table:

    xlpivot build sales.csv --rows Region --columns Quarter --values Revenue:sum:currency,Units:count -o report.xlsx

Open `report.xlsx` in Excel. The pivot is on the Summary sheet, and the command has already checked that its numbers match the data. More examples:

    xlpivot build orders.xlsx --sheet Orders --rows Region,Product --values Revenue:sum -o orders-report.xlsx
    xlpivot build sales.csv --parse-dates Date --rows Date --group-dates Date:years,months --values Revenue:sum -o by-month.xlsx
    xlpivot build sales.csv --rows Region --values Revenue:sum --sort Region:desc --show-as Revenue:percent_of_total -o share.xlsx

`--values` takes `FIELD:FUNCTION[:FORMAT]` items separated by commas. The function is `sum`, `count`, `average`, `min` or `max`, and the format is a shortcut such as `currency` or an Excel number format. A format that holds a comma goes in a repeated `--value`, for example `--value "Revenue:sum:#,##0.0"`.

In a CSV file, columns of whole or decimal numbers become numbers, `true` and `false` become booleans, and everything else stays text, so a code such as `007` keeps its zeros. Dates stay text unless you name the column in `--parse-dates` (format `2026-01-31` or `2026-01-31 14:30:00`). A source with more than 1,048,575 rows is refused before anything is written.

The options mirror `xlpivot.add`: `--columns`, `--filters`, `--layout` (compact, outline, tabular or classic), `--sort`, `--sort-by-value`, `--group-dates`, `--show-as`, `--filter-value`, `--hide`, `--no-subtotals`, `--no-grand-total-row`, `--no-grand-total-column`, `--values-on-rows`, `--repeat-item-labels`, `--subtotal-position`, `--refresh-on-open`, `--name`, `--data-sheet`, `--pivot-sheet`, `--target`, `--style`, `--currency-symbol` and the two header captions. `xlpivot build --help` lists them with examples. The exit code is 0 when the pivot is current, 1 when it is not, and 2 for an error.

## Reports from a spec file

A report with several pivots, on several sheets, goes in one YAML file (needs `xlpivot[yaml]`). Keep the file in version control and build the report with one command:

    output: sales-report.xlsx
    sources:
      sales: {path: sales.csv, parse_dates: [Date]}
    sheets:
      - name: Summary
        title: "Sales by region"
        pivots:
          - source: sales
            at: A3
            rows: [Region]
            columns: [Quarter]
            values: {Revenue: [sum, currency], Units: count}
          - source: sales
            at: J3
            rows: [Quarter]
            values: {Revenue: sum}

Build it, and check it, with:

    xlpivot build report.yml

Or from Python, with a file or a dict: `xlpivot.build_report("report.yml")`.

- **sources** name the data. Each is a `path:` to a `.csv`, `.parquet` or `.xlsx` file (with `sheet:` for Excel and `parse_dates:` for CSV), or a `table:` name that Spark reads when the spec runs on Databricks. Every source becomes a data sheet named after it.
- **sheets** hold the pivots. `title:` writes text in A1. Each pivot has a `source`, an optional `at` cell, `rows`, `columns`, `filters` and `values`, and every other option of `xlpivot.add` under the same name: `layout`, `sort`, `sort_by_value`, `group_dates`, `show_values_as`, `subtotals`, `refresh_on_open`, `autofit` and the rest. A value is `{Revenue: sum}` or `{Revenue: [sum, currency]}`.
- Without `at`, the first pivot of a sheet goes in column A at row 3 (lower when it has filters, one row for each plus one empty row), and each next pivot goes below the one before, two rows apart. Give `at` to place a pivot yourself.
- In a Python dict spec a source can also be `{frame: df}`, a pandas, Polars or Spark DataFrame, as `xlpivot.build_report({"output": ..., "sources": {"sales": {"frame": df}}, ...})`.
- Paths are relative to the spec file. Without `output`, `-o` names the workbook.
- The whole spec is checked before anything is written. Every error names its place and line, for example `sheets[0].pivots[1].values (line 14): the source 'sales' has no field 'Revenu'. Fields found: Region, Quarter, Revenue. Did you mean 'Revenue'?`. Overlapping pivots, an unknown source and unknown keys are refused the same way.
- Pivots on one source may group dates differently. Each grouping gets its own pivot cache over the same data sheet, as Excel does, so the data is not copied.

Two complete specs, with the data they read and the workbooks they produce, are in [examples/reports](https://github.com/ven-nbondala-tf/xlpivot/tree/main/examples/reports).

## For AI assistants

xlpivot is meant to be driven by an assistant as well as by people. Three entry points:

- **Agent skill.** [integrations/skill/xlpivot/SKILL.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/integrations/skill/xlpivot/SKILL.md) tells an assistant when to use xlpivot, the one-command and Python ways to build a pivot, to run `xlpivot check` afterwards, and the limits. Copy the folder into your assistant's skills folder, for example `~/.claude/skills/xlpivot/` for Claude Code.
- **MCP server.** `pip install 'xlpivot[mcp]'` adds `xlpivot-mcp`, a stdio server with three tools: `describe_source` (columns, types, row count and five sample rows), `build_pivot` (rows, columns, values and the other build options, then the check) and `check`. It reads and writes only inside the folder you give with `--root`, refuses any path outside it (symbolic links included), never deletes anything, and never overwrites a file unless `overwrite` is true.
- **llms.txt.** [llms.txt](https://github.com/ven-nbondala-tf/xlpivot/blob/main/llms.txt) at the root of the repository summarises the project and links the documentation for language models.

To add the server to Claude Code:

```bash
claude mcp add xlpivot -- xlpivot-mcp --root /path/to/your/data
```

To add it to Claude Desktop, put this in `claude_desktop_config.json` under `mcpServers`, with the full path to `xlpivot-mcp` if it is not on your PATH:

```json
{
  "mcpServers": {
    "xlpivot": {
      "command": "xlpivot-mcp",
      "args": ["--root", "/path/to/your/data"]
    }
  }
}
```

Then ask, for example: "Build a pivot of revenue by region and quarter from sales.csv and save it as report.xlsx."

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

A field can have two aggregations. Pass `values` as a list of pairs:

    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        rows=["Region"],
        values=[("Revenue", "sum"), ("Revenue", "count")],
        name="RevenueAndCount",
    )

Options: `grand_total_row=False` and `grand_total_column=False` remove the totals, `style="PivotStyleMedium9"` picks a built-in style, and `refresh_on_open=True` makes Excel refresh when the file opens. `refresh_on_open` defaults to `False`: Excel shows the stored values, which match a refresh in our checks, until someone refreshes.

`xlpivot.save(wb, path)` does the same as `wb.save(path)`.

Keyword options such as `layout`, `subtotal_position`, `style`, aggregations and sort directions accept any case. On/off options such as `grand_total_row` accept only `True` or `False`.

## Dashboards

A `dashboard:` section in a report spec builds a workbook with a designed first sheet: a title banner, KPI tiles, charts, slicers and links to the other sheets. Every number comes from a pivot table, so `xlpivot check` covers the tiles, and `xlpivot refresh` updates them.

```yaml
output: sales-dashboard.xlsx
theme: ocean
sources:
  sales: {path: sales.csv, parse_dates: [Date]}
dashboard:
  title: Sales dashboard
  subtitle: Revenue and units by region, channel and month
  kpis:
    - {label: Revenue, value: "Revenue:sum:currency"}
    - {label: Units sold, value: "Units:sum:number"}
  slicers: [Region, Channel]
  charts:
    - {title: Revenue by region, type: column, rows: Region, values: "Revenue:sum:currency", data_labels: true}
    - {title: Revenue by channel, type: pie, rows: Channel, values: "Revenue:sum", data_labels: true, label_content: [category, percent]}
    - {title: Revenue by month, type: line, rows: Date, group_dates: {Date: [months]}, values: "Revenue:sum:currency", x_title: Month}
```

The workbook has three kinds of sheet:

- **Dashboard** (first and active): gridlines off, one landscape page when printed. The KPI tiles are `GETPIVOTDATA` formulas with their values stored, so they show in viewers that do not calculate.
- **Pivot data**: the pivots behind the tiles and charts, with small headings. `hide_pivot_sheet: true` hides it.
- One **data sheet** per source, as a styled Excel table with banded rows, a header filter, frozen header row and number formats.

Keys of `dashboard`:

- `title`, `subtitle`: the banner and the line below it. The date the workbook was built is shown on the right.
- `kpis`: a list of `{label, value}`. `value` is `Field:function` or `Field:function:format`, such as `Revenue:sum:currency`. Add `source:` when the spec has more than one source. A tile can also take `filter_values: {Entity: [EMEA]}` or `hide_items: {Account: [Revenue]}`, which is refused for a field that is also a slicer.
- `charts`: a list of `{title, type, rows, values, ...}`. `type` is `column`, `bar` (or `clustered bar`), `line` or `pie`. Each chart has exactly one row field. Besides `source`, `rows`, `columns`, `filters` and `values`, a chart accepts `group_dates`, `sort`, `sort_by_value`, `filter_values`, `hide_items`, `show_values_as` and `subtotals`, and every chart option listed under "Pivot charts" below.
- `slicers`: the fields to offer as slicers. Each slicer filters every pivot, chart and KPI tile built on the same source. A date grouped in a chart is offered as `Months (Date)`, `Quarters (Date)` or `Years (Date)`. Excel adds two items to a grouped date, one for dates before the range and one for dates after it, and Excel for Mac always lists them in the slicer (greyed, because they hold no data). For a cleaner slicer, add a text column such as `Quarter` to the source and slice on that, as the finance example does.
- `columns` (1 to 3, default 2) and `chart_rows` (default 16): the grid of charts.
- `theme`, at the top of the spec: `ocean`, `slate`, `forest` or `mono`, or `{colors: {primary: "1F4E79", accent: "..."}}`. A colour whose text would be below 4.5:1 contrast is refused with the measured ratio.

All pivots of one source share one pivot cache, which is what lets a slicer reach all of them. When a chart groups a date, every other pivot of that source carries the same grouping unused, and two charts of one source cannot group dates differently. A chart cannot use `filter_values` or `hide_items` on a field that is also a slicer, because the slicer filters every chart of the source and the two would disagree. The whole section is checked before anything is written, and each error names its line, for example `dashboard.kpis[0].value (line 7)`.

Do not load and save a dashboard with openpyxl: openpyxl drops the slicers and charts it does not read, and `xlpivot check` cannot tell. Rebuild the dashboard from its spec with `xlpivot build`, or update it with `xlpivot refresh`, which keeps everything else in the file.

Two complete dashboards, a finance report of actual against budget and a Databricks cost report, are in [examples/dashboards](https://github.com/ven-nbondala-tf/xlpivot/tree/main/examples/dashboards).

## Pivot charts and slicers

Without a spec, add a chart or a slicer to any sheet from Python. `add` returns the `PivotInfo` that both need.

```python
import xlpivot

info = xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], rows=["Region"], values={"Revenue": "sum"})
xlpivot.add_chart(
    wb["Summary"], info, kind="column", anchor="E3", title="Revenue by region",
    x_title="Region", y_title="Revenue", data_labels=True, label_format="#,##0",
)
xlpivot.add_slicer(wb["Summary"], info, "Region", anchor="E20")
```

The chart is a pivot chart: it follows its pivot when the pivot is filtered or refreshed, and a slicer filters it. Options of `add_chart`: `kind` (`column`, `bar`, `line`, `pie`), `title`, `width`, `height`, `colors`, `legend` (`False`, `"right"`, `"left"`, `"top"`, `"bottom"`), `x_title`, `y_title`, `data_labels`, `label_content` (any of `value`, `category`, `series`, `percent`), `label_format`, `label_position`, `gridlines`, `grouping` (`"stacked"` or `"percent"` for columns and bars), `y_min`, `y_max`, `y_format`, `x_label_rotation`, `gap_width`, `markers`, `smooth` and `font_size`. A pie chart needs one value field and one row field. Column and bar charts start at zero unless a value is negative.

`add_slicer(ws, info, field, anchor=..., connect=[...], caption=..., width=..., height=...)` draws a slicer for a field of the pivot's source. `connect` lists the other pivots (of the same source and grouping) it also filters. Which items are selected when the file opens follows `hide_items` and `filter_values` of the pivots. A slicer needs all its pivots on one pivot cache, so pivots that group dates differently cannot share a slicer.

`xlpivot.refresh` keeps charts and slicers. When the data gets a new item (a new entity or account, say), the slicer gets it too: it is selected if every item was selected, and left out if you had chosen only some, as Excel does. Items that are gone leave the slicer.

## Column widths

Excel keeps every column at its default width unless something sets another one, so a currency total shows `########` and a long label is cut. xlpivot fits the columns of each pivot to what they show: numbers as their number format prints them (currency symbol, thousands separators, percent, dates), the filter cells, the indent of the compact layout, the expand buttons and the bold of totals. The minimum is 8 and the maximum is 60 characters.

It only widens. A column that is already wider keeps its width, because it may hold other content. `from_dataframe`, `from_spark`, `xlpivot build` and spec files also fit the `Data` sheet and freeze its header row. `xlpivot.refresh` fits the columns again, because a refresh can bring wider numbers or new items.

![A pivot of two years by month with Department and Account rows and two filters, as Excel for Mac shows it: every total and label fits its column](https://raw.githubusercontent.com/ven-nbondala-tf/xlpivot/main/docs/images/autofit-after.png)

The same pivot as Excel for Mac shows it, with the widths xlpivot sets. Without them, every value in this pivot shows as `#########` and the labels are cut.

Pass `autofit=False` (`--no-autofit` on the command line, `autofit: false` on a pivot in a spec) to leave the widths alone. xlpivot then also leaves Excel's own "Autofit column widths on update" off, so Excel keeps your widths when someone refreshes. With the default, that Excel setting is on, as in a pivot Excel makes.

## From a DataFrame

`xlpivot.from_dataframe` writes a pandas, Polars or Spark DataFrame to a `Data` sheet, adds one pivot on a `Summary` sheet, and saves the file:

    import xlpivot

    xlpivot.from_dataframe(
        df,  # a pandas, Polars or Spark DataFrame
        "report.xlsx",
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": ("sum", "currency")},
    )

It takes the same `rows`, `columns`, `values`, `filters` and options as `add`. `name`, `data_sheet`, `pivot_sheet` and `target` choose the pivot name, the two sheet names and the top-left cell. `target` defaults to `A3`, one row lower for each filter after the first, so the filter cells fit above the pivot. It returns the same `PivotInfo` as `add`.

What it does with your data:

- Dates with no time of day get the number format `yyyy-mm-dd`, so labels do not show `00:00:00`.
- Time zones are dropped and the wall-clock time is kept.
- Booleans stay true/false cells, and the pivot shows them as TRUE and FALSE, as Excel does.
- Missing values (`None`, `NaN`, `NaT`) become empty cells.
- `Decimal` values become numbers, as in `add`.
- It refuses more than 1,048,575 data rows, column names that are not text or are duplicated, multi-level columns, and values Excel cannot show in a cell, such as time differences. Nothing is written in those cases.

The file is written to a temporary local file and then copied to `path`, so `path` can be a Unity Catalog volume such as `/Volumes/<catalog>/<schema>/<volume>/report.xlsx`. Saving an .xlsx directly to a volume fails with `OSError: [Errno 5]`, because the format needs random-access writes. `xlpivot.save(wb, path)` does the same for a workbook you built yourself.

A Spark DataFrame is counted first and then collected to the driver, so it must fit in memory there. `xlpivot.from_spark` does the same for Spark and is the name to use in a notebook. For a workbook with several pivots, build it with openpyxl and call `add` for each one.

## On Databricks

Build the pivot in a notebook, save it to a volume, and check the saved file:

```python
import xlpivot

xlpivot.from_spark(
    spark.table("<catalog>.<schema>.<table>"),
    "/Volumes/<catalog>/<schema>/<volume>/report.xlsx",
    rows=["region"],
    columns=["quarter"],
    values={"revenue": ("sum", "currency")},
)
print(xlpivot.check("/Volumes/<catalog>/<schema>/<volume>/report.xlsx"))
```

- `from_spark` counts the rows first and refuses more than 1,048,575 (Excel's limit) before collecting anything, so filter or aggregate in Spark when the table is large. It then collects the table on the driver. `from_dataframe` accepts a Spark DataFrame as well.
- Spark `DECIMAL` columns arrive as `Decimal` objects and stay exact until xlpivot writes them as numbers, as described in [Decimal values](#decimal-values). Dates and timestamps keep their types.
- A volume does not allow the random writes that `Workbook.save` makes, so `wb.save("/Volumes/...")` fails with `OSError: [Errno 5]`. `from_dataframe` and `xlpivot.save(wb, path)` write to a local temporary file and copy it, so they work on a volume.
- `xlpivot.check(path)` reads the saved file and reports `current` for each pivot whose stored numbers match the source. Use `help(xlpivot.add)` for every option.

A workbook with several pivots is built with openpyxl and saved the same way:

```python
import openpyxl
import xlpivot

wb = openpyxl.Workbook()
wb.active.title = "Data"
# ... write the header row and the data to wb["Data"] ...
xlpivot.add(
    wb["Data"], target="Summary!A3", rows=["region"], values={"revenue": "sum"}, name="ByRegion"
)
xlpivot.save(wb, "/Volumes/<catalog>/<schema>/<volume>/report.xlsx")
```

A text target such as `"Summary!A3"` creates the `Summary` sheet after the source sheet when it does not exist. With a cell target such as `wb["Summary"]["A3"]`, create the sheet first with `wb.create_sheet("Summary")`.

## Decimal values

`decimal.Decimal` works wherever a number does: in source cells, in value fields, and as row, column and filter items. Spark DECIMAL columns arrive as `Decimal` through `collect()`, so you can write them straight into the Data sheet.

    from decimal import Decimal

    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Region", "Revenue"])
    ws.append(["East", Decimal("10.25")])

xlpivot converts a `Decimal` to a float, because Excel stores doubles. Digits beyond about 15 significant digits are lost. `Decimal("NaN")` and infinities raise `PivotValidationError`.

## Number formats

Give a value field a format as a third element, or as the second element in the dict form:

    values=[("Revenue", "sum", "currency"), ("Units", "sum", "number")]
    values={"Revenue": ("sum", "currency")}
    values={"Revenue": ("sum", {"number_format": "0.000"})}

The shortcuts are `"currency"` (`"$"#,##0.00`), `"number"` (`#,##0`), `"number2"` (`#,##0.00`) and `"percent"` (`0.0%`). Any Excel format string also works. `currency_symbol="€"` changes the symbol that `"currency"` uses. The format is set on the pivot's value field and on the cells xlpivot writes, and Excel keeps it after a refresh.

## Totals and subtotals

    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="NoQuarterSubtotals",
        rows=["Region", "Quarter", "Product"], values={"Revenue": "sum"},
        subtotals={"Quarter": False},
    )

- `grand_total_row` and `grand_total_column` turn the grand totals on or off in every layout.
- `subtotals` is `True`, `False`, or a dict by field name for any row or column field. The last row field and the last column field have nothing to subtotal, so their entry has no effect.
- `subtotal_position` is `"top"` (the default for compact and outline) or `"bottom"`. The tabular layout always puts subtotals at the bottom, as Excel does, and asking for `"top"` there raises `UnsupportedPivotFeature`.
- `subtotal_function` accepts `"default"`, which follows the value's aggregation. Other functions raise `UnsupportedPivotFeature`.

## Layouts

    data, summary = wb["Data"], wb["Summary"]
    pivot = dict(rows=["Region", "Product"], columns=["Quarter"], values={"Revenue": "sum"})

    xlpivot.add(data, target=summary["A3"], name="Tabular", layout="tabular", **pivot)    # "compact" (default), "outline" or "tabular"
    xlpivot.add(data, target=summary["A20"], name="Classic", classic=True, **pivot)       # Classic PivotTable layout, with drag-and-drop in the grid
    xlpivot.add(data, target=summary["A40"], name="Outline", layout="outline", repeat_item_labels=True, **pivot)
    xlpivot.add(data, target=summary["A60"], name="Captions", row_header_caption="Region", column_header_caption="Quarter", **pivot)

- `classic=True` is the tabular layout with Excel's "Classic PivotTable layout" turned on. It needs at least one row field.
- `repeat_item_labels=True` repeats item labels in the outline and tabular layouts.
- Repeated labels are stored in an extension that openpyxl drops when it saves a file it loaded. Add every pivot before you re-save with openpyxl, or rebuild the workbook. `xlpivot.check` reports such a file as "not checked" and says why.
- `row_header_caption` and `column_header_caption` replace "Row Labels" and "Column Labels" in the compact layout.
- In the outline, tabular and classic layouts, each row field has its own column, and the header cells show the field names (`Region`, `Product`), as Excel draws them. The column fields are named across the top row, followed by `Values` when several values share the columns.
- `values_on_rows=True` works in the outline, tabular and classic layouts with exactly two value fields, at most one column field, and no filter field, sorting or `show_values_as`. The value names get their own `Values` column, as in Excel.

## Field combinations

Every combination of these works, with each combination checked as described in [docs/LIMITS.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/LIMITS.md):

- 0 to 6 row fields, and 0 to 2 column fields. With no row field you need one column field and one value field.
- 1 to 10 value fields, laid out across the columns, or down the rows with `values_on_rows=True` (two or more values and at least one row field in the compact layout, exactly two values in the other layouts).
- Any number of filter fields, with any of the above.

Anything else raises `UnsupportedPivotFeature` and names the combination.

## Refresh a file without Excel

`xlpivot.refresh` recalculates every pivot in an existing file from its current source and writes the new numbers into the cells and the cache. Nobody needs to open Excel, so a scheduled job can update a report:

    import xlpivot

    report = xlpivot.refresh("report.xlsx")              # updates the file in place
    report = xlpivot.refresh("report.xlsx", "new.xlsx")  # or write a copy
    print(report)

The report lists each pivot with its old and new location and "refreshed" or "not refreshed". When a pivot is not refreshed, the line below it says why. `report.ok` is true when every pivot was refreshed.

What it does:

- A pivot grows or shrinks with its data, including new row, column and filter items.
- A worksheet source follows the block of data that starts at its header, down to its last row. It grows when rows are added and shrinks when rows are deleted or cleared at the end. Pass `extend_source=False` to keep the old range. A table source follows the table, so extend the table first.
- The pivot keeps its fields, layout, totals, number formats, captions and style.
- A pivot that would grow into cells that hold values is left as it is and reported as "not refreshed". Nothing is overwritten.
- A pivot xlpivot cannot model, for example one with conditional formats, is left as it is and reported.

- A pivot with formatting set in Excel (bold totals, coloured cells) is left as it is and reported, because a rebuilt pivot would lose that formatting.

`refresh` changes only the parts of the file that hold a pivot: the pivot table, its cache and the cells of the pivot. Every other part is copied byte for byte, so charts, images, shapes, formulas, conditional formatting, tables, styles and slicers stay exactly as they were. Column widths are not changed either: Excel refits them when the pivot is refreshed in Excel, if the pivot was written with autofit.

- Formulas outside the pivot keep their saved results until Excel recalculates them. Formulas in the source are read through their saved results. If a formula in the source range has no saved result, the pivot is not refreshed and the note says so. Open the file in Excel and save it, then refresh again.
- A pivot with a slicer is refreshed when the items the slicer uses are the same as before. If an item was added or removed, the pivot is reported as not refreshed, because the slicer would no longer match. The same holds for a pivot left as it is that shares its cache with a pivot that changed.
- A macro-enabled workbook (`vbaProject.bin`) is refused, and nothing is changed.

## Sort items

Items are in ascending order of their names by default. `sort` orders a row or column field by name, and `sort_by_value` orders a row field by its totals:

    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="Sales", rows=["Region"],
        values={"Revenue": "sum"},
        sort_by_value={"Region": "descending"},   # largest total first
    )

    xlpivot.add(
        wb["Data"], target=wb["Summary"]["H3"], name="ByProduct", rows=["Region", "Product"],
        values={"Revenue": "sum"},
        sort={"Region": "descending", "Product": "ascending"},
    )

Use `"ascending"` or `"descending"` (`"asc"` and `"desc"` also work). Descending by name is the exact reverse of ascending, so a blank item comes first. When two items have the same total, a descending sort keeps them in the order they first appear in the source, and an ascending sort is the exact reverse, as in Excel. Sorting by value needs one row field, no column fields and one value field, and each item needs at least one number. `check` and `refresh` read the sort back from a file, so a sorted pivot stays sorted after a refresh.

## Group dates

`group_dates` groups a date field by years, quarters and months, as Excel's Group Field does. Name the date field in `rows` or `columns` as usual, and say which levels you want:

    import datetime as dt

    data = wb["Data"]                       # a Date column of whole days, with a date format
    data["G1"] = "Date"
    for n, cell in enumerate(data["G"][1:], start=1):
        cell.value = dt.datetime(2023, 1, 1) + dt.timedelta(days=n * 50)
        cell.number_format = "yyyy-mm-dd"

    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="ByPeriod", rows=["Date"],
        values={"Revenue": "sum"},
        group_dates={"Date": ["years", "months"]},   # 2023 > Feb, May ... 2024 > Jan, Feb ...
    )

Pivots on one source may group a date field differently, or one of them not at all. Each grouping gets its own pivot cache over the same data sheet, as Excel does, so the data is not copied.

The levels are `"years"`, `"quarters"` and `"months"`, in any case and any order. Each level becomes its own field, with the largest first (`Years (Date)`, `Quarters (Date)`, `Months (Date)`). Months of different years under one year stay apart, but with months alone, January 2023 and January 2024 add up in `Jan`, as in Excel. Grouping works in the compact layout, with the date as a row or column field, for one date field in a source. The date column must hold whole days with no blanks. Every pivot on one source must use the same `group_dates`, because they share one cache. `check` and `refresh` read the grouping back from a file.

## Show values as

`show_values_as` shows a value field as a share of the grand total, of its column or of its row, as Excel's "Show Values As" does:

    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="Share", rows=["Region"], columns=["Quarter"],
        values={"Revenue": "sum", "Units": "sum"},
        show_values_as={"Revenue": "percent_of_column"},   # Units stay plain
    )

The options are `"percent_of_total"`, `"percent_of_column"` and `"percent_of_row"`, in any case. Name a field that is used twice in `values` as a pair, for example `{("Revenue", "sum"): "percent_of_total"}`. Each cell is divided by the same aggregate of the grand total, the column or the row (a sum by a sum, an average by an average), so a group with no numbers shows 0. The cells use the format `0.00%` unless you give the value field a number format. A total of zero or an empty total (for example a column with no numbers yet) makes every cell that uses it show `#DIV/0!`, written as an error value, as Excel does. Sorting by value cannot be combined with `show_values_as`.

## Large sources

Building is linear in the number of source rows. For a source of 200,000 rows and a pivot with 50 regions by 200 products as rows, 30 day columns and `percent_of_column`, on a laptop: `add` takes about 2 s, saving the workbook 4 s, `check` 7 s and `refresh` 20 s.

## Command line

`pip install xlpivot` also installs the `xlpivot` command. Use it in a shell, a scheduled job or CI:

    xlpivot check report.xlsx other.xlsx          # compare each pivot with its source
    xlpivot refresh report.xlsx                   # recalculate in place
    xlpivot refresh report.xlsx --out new.xlsx    # write a copy
    xlpivot refresh report.xlsx --no-extend       # keep the source range as it is
    xlpivot check report.xlsx --strict            # also fail when new rows are waiting
    xlpivot check report.xlsx --json              # machine-readable output
    xlpivot build sales.csv --rows Region --values Revenue:sum -o report.xlsx   # see Quick start

`python -m xlpivot` runs the same command. The output is the same text as `print(report)` in Python.

Exit codes:

| Code | Meaning |
|---|---|
| 0 | Every pivot is current (`check`) or refreshed (`refresh`). A file with no pivots is also 0. |
| 1 | A pivot is stale, not checked or not refreshed. |
| 2 | An error: a missing or unreadable file, a macro-enabled file that `refresh` refuses, or a wrong option. |

With `--json`, `check` prints `{"ok": ..., "files": [...]}` with each pivot's name, sheet, location, source, status, differences and notes. `refresh` prints one object with each pivot's old and new location, status and notes. An error is reported in the JSON as `"error"`, with exit code 2. When `check` is given several files, it continues after an error and exits with the worst result.

`check` exits 0 for a file whose pivots are current even when data was added below the saved source range, because the stored numbers still match that range. The report carries a warning for it. With `--strict`, any warning also gives exit code 1, so a CI job catches a report that has not picked up new data. In `--json`, `ok` follows `--strict`, and `warnings` lists the notes.

A CI step that fails when a report is out of date, or has not taken in new rows:

    xlpivot check --strict reports/*.xlsx

## Where the parts of a pivot are

`add` and `build_report` return a `PivotInfo` for each pivot with the ranges of its parts, so a formula, a chart or a dashboard can point at the pivot without counting rows. Every range is text such as `"B9:E14"` on `info.sheet`, or None when the pivot has no such part:

    info = xlpivot.add(wb["Data"], target=wb["Summary"]["A6"], name="ByQuarter",
                       rows=["Quarter"], columns=["Region"], filters=["Channel"],
                       values={"Units": "sum", "Revenue": "sum"})
    info.location            # 'A6:G12'
    info.filter_range        # 'A4:B4', the filter cells above the pivot
    info.row_labels          # 'A9:A11', the row label cells, without the grand total row
    info.values              # 'B9:E11', without the grand total row and column
    info.grand_total_row     # 'B12:E12', without the corner
    info.grand_total_column  # 'F9:G11', without the corner
    info.grand_total         # 'F12:G12', the corner where both totals meet
    info.value_fields        # {'Sum of Units': ('B9:B11', 'D9:D11'), 'Sum of Revenue': ('C9:C11', 'E9:E11')}

`values` and the ranges in `value_fields` hold the numbers of the body only. With two or more row fields in a compact layout, a parent item shows the total of its children in the same column, so sum only one level of rows. `value_fields` gives one range for each column that shows the field, and one for each run of rows when the layout puts captions between the rows.

## Read the totals with pandas

A file written by xlpivot read by pandas shows the real totals, because the cells hold them:

    >>> pandas.read_excel("sales.xlsx", sheet_name="Summary", header=None, skiprows=2, usecols="A:B")
                0               1
    0  Row Labels  Sum of Revenue
    1        East             570
    2       North             400
    3        West             800
    4 Grand Total            1770

## Choose filter values and hide items

Pick the items a filter shows, and hide items of a row or column field. The numbers follow the choice: totals, subtotals, percents and grouped dates count only the items that stay, as Excel shows them.

    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A5"], rows=["Product"], columns=["Quarter"],
        filters=["Region", "Channel"], values={"Revenue": "sum"}, name="Chosen",
        filter_values={"Region": ["West", "East"], "Channel": "Online"},  # several, or one
        hide_items={"Product": ["Gadget"]},
    )

An unknown item is refused and the items found are listed: `Region has no item 'Wes'. Items found: East, North, West.` Hiding every item of a field is refused. On the command line use `--filter-value Region=West,East` and `--hide Product=Gadget` (both can repeat), in a spec `filter_values:` and `hide_items:`, and in `xlpivot-mcp` the same two names. `xlpivot check` models the choice, and `xlpivot refresh` keeps it: an item that left the data is dropped from the choice with a note.

## Recipes

Two pivots on one sheet, side by side. Each pivot needs its own columns, so leave a gap:

    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], rows=["Region"],
                values={"Revenue": ("sum", "currency")}, name="ByRegion")
    xlpivot.add(wb["Data"], target=wb["Summary"]["F3"], rows=["Quarter"],
                values={"Revenue": "sum"}, name="ByQuarter")
    wb.save("two-pivots.xlsx")

A pivot with two filters (it works the same with five or eight). The filters sit above the pivot, one row each, and one empty row separates them from it, so the target is in row 4 or lower:

    xlpivot.add(wb["Data"], target=wb["Summary"]["A5"], rows=["Region"], columns=["Quarter"],
                filters=["Channel", "Product"], values={"Revenue": "sum"}, name="Filtered")
    wb.save("filtered.xlsx")

A report with several pivots from DataFrames you already have, with no files and no `at`:

    xlpivot.build_report(
        {
            "output": "frames.xlsx",
            "sources": {"sales": {"frame": df}},
            "sheets": [
                {
                    "name": "Summary",
                    "title": "Sales",
                    "pivots": [
                        {"source": "sales", "rows": ["Region"], "values": {"Revenue": "sum"}},
                        {"source": "sales", "rows": ["Quarter"], "values": {"Revenue": "sum"}},
                    ],
                }
            ],
        },
        base_dir=".",
    )

A table you wrote with openpyxl next to the pivots, for example the helper table behind a chart. `xlpivot.autofit` gives its columns the same widths as the pivot columns, so a currency total does not show `########`. It works on any sheet, or on one range, widens only, and returns the columns it widened:

    ws = wb.create_sheet("Charts")
    ws["B2"] = 2410413.69
    ws["B2"].number_format = '"$"#,##0.00'
    xlpivot.autofit(ws)            # {'B': 12.11}
    xlpivot.autofit(ws, "A1:D40")  # only those cells

Formulas, merged cells, cells that wrap their text and titles in a font of 14 pt or more are left out, because they do not set the width of their column.

A pivot that keeps the column widths you set, for a template with its own layout:

    wb["Summary"].column_dimensions["A"].width = 30
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], rows=["Region"],
                values={"Revenue": "sum"}, name="Template", autofit=False)
    wb.save("template.xlsx")

A CI step that fails when a committed report no longer matches its data:

    xlpivot check --strict report.xlsx

## Public API

The public API is the names in `xlpivot.__all__`: `add`, `from_dataframe`, `from_spark`, `build_report`, `refresh`, `check`, `save`, `autofit`, `add_chart`, `add_slicer`, the result and error classes, and `__version__`. Everything else, including modules such as `xlpivot.compute`, `xlpivot.widths` and `xlpivot.xml`, is internal and can change in any release.

## What is supported

- Sources: a worksheet's used range, an explicit range, or an Excel table.
- Up to six row fields, two column fields, ten value fields and any number of filter fields, in the compact, outline, tabular and classic layouts. See [limits](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/LIMITS.md).
- Number formats on value fields, header captions, per-field subtotals and `Decimal` values.
- sum, count, average, min and max. A group with no numbers shows an empty cell, as in Excel.
- Grand totals, which you can turn off.
- Several pivots in one workbook, including several on one source. They share one cache, except that pivots grouping dates differently each get their own.
- Pivot charts (column, bar, line, pie), slicers, and dashboards with KPI tiles built from a spec.
- Text, numbers, `Decimal` values, true/false values, dates and blanks in the source. A date column works as a row, column or filter field, and can be grouped by years, quarters and months.

A request that is wrong raises `PivotValidationError`, a file that is not a workbook raises `PivotFileError`, and everything else xlpivot does not write raises `UnsupportedPivotFeature` with the name of the feature. All three are `PivotError`. See [docs/LIMITS.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/LIMITS.md) for the full list.

## Check a file

    report = xlpivot.check("sales.xlsx")
    print(report)

For each pivot, `check` reads the definition, reads the source range, recalculates the pivot, and compares the result with the numbers stored in the cells. A pivot is one of:

- current: the stored numbers equal a fresh calculation
- stale: they differ. The report lists the cells.
- not checked: the pivot uses something xlpivot cannot calculate, such as a hidden item. The report says why.

`report.ok` is true only when every pivot is current. This works on files made by Excel too, as long as the layout is one xlpivot supports. `check` also notes when the data continues below the saved source range, for example after rows were appended. The status stays "current", because the stored numbers match the saved range, and the note appears in the report and in `report.warnings`. To bring a file up to date without Excel, run `xlpivot.refresh`.

## Examples

- [examples/sales_report_from_dataframe.py](https://github.com/ven-nbondala-tf/xlpivot/blob/main/examples/sales_report_from_dataframe.py): a report from a pandas DataFrame
- [examples/several_pivots_one_source.py](https://github.com/ven-nbondala-tf/xlpivot/blob/main/examples/several_pivots_one_source.py): four pivots on one source
- [examples/reports](https://github.com/ven-nbondala-tf/xlpivot/tree/main/examples/reports): a cost report and a sales report, each built from a spec file
- [examples/dashboards](https://github.com/ven-nbondala-tf/xlpivot/tree/main/examples/dashboards): a finance dashboard and a Databricks cost dashboard, each built from a spec file
- [examples/excel_table_source.py](https://github.com/ven-nbondala-tf/xlpivot/blob/main/examples/excel_table_source.py): an Excel table as the source

How it works is in [docs/ARCHITECTURE.md](https://github.com/ven-nbondala-tf/xlpivot/blob/main/docs/ARCHITECTURE.md).

## Roadmap

No dates, only an order. React with a thumbs-up on the matching issue to move something up, or open a feature request.

**Delivered**

- 0.2: two row fields with a column field or several values, and three row fields; number formats for value fields; tabular, outline and classic layouts; `Decimal` values; `from_dataframe`; saving to a Unity Catalog volume
- 0.3: `xlpivot.refresh`, which recalculates the pivots in a file without Excel
- 0.4: the `xlpivot check` and `xlpivot refresh` commands, with `--json` and `--strict`
- 0.5: true/false values in the source
- 0.6: sorting by name and by value (`sort`, `sort_by_value`)
- 0.7: groups with no numbers for `average`, `min` and `max`
- 0.8: a date field as a row, column or filter field, including repeated days, blanks and times of day
- 0.9: `values_on_rows` with several row fields and with column fields
- 0.10: "Show values as" percent of grand total, column and row (`show_values_as`)
- 0.12: group dates by years, quarters and months (`group_dates`)
- 0.13: the outline, tabular and classic layouts compared with 56 pivots Excel for Mac built, `values_on_rows` in those layouts, a text target that creates its sheet, full docstrings
- 0.13.2: every release is checked in Excel for Windows as well (issue #5)
- 0.14: `xlpivot build` from CSV, parquet and Excel files, `from_spark`, Polars DataFrames
- 0.15: reports from a YAML spec file (`xlpivot build report.yml`, `build_report`), the `xlpivot-mcp` server, an agent skill and `llms.txt`
- 0.16: columns that fit what they show (`autofit`), DataFrame sources and automatic placement in spec files, a Recipes section
- 0.17: choose filter values and hide items (`filter_values`, `hide_items`), up to six row fields, ten value fields and any number of filter fields
- 0.18: dashboards from a spec (KPI tiles, themes, charts, slicers), pivot charts and slicers from Python, several date groupings on one source, refresh that keeps charts, slicers and tiles

**Next**

- [Subtotal functions other than the default](https://github.com/ven-nbondala-tf/xlpivot/issues/16)
- [Three or more column fields](https://github.com/ven-nbondala-tf/xlpivot/issues/10)
- [Calculated fields such as Profit = Revenue - Cost](https://github.com/ven-nbondala-tf/xlpivot/issues/44)
- [Top 10 and value filters](https://github.com/ven-nbondala-tf/xlpivot/issues/45)

**Later**

- [More "Show values as" options: parent totals, running totals, differences, rank and index](https://github.com/ven-nbondala-tf/xlpivot/issues/11)
- [Times and durations in the source](https://github.com/ven-nbondala-tf/xlpivot/issues/36)

**Before 1.0**

- A stable API, with no breaking changes after 1.0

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
