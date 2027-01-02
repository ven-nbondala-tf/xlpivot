# Changelog

## 0.18.5 - 2027-01-02

Fixed

- The committed example dashboards are rebuilt with this version, so they carry the chart and slicer counts that let `check` warn after an openpyxl re-save. A test keeps them current.
- Four refusals in `add_chart` (a pivot without values, `values_on_rows`, several row fields, a pie chart with several series) no longer read as "xlpivot does not support A chart is drawn from ... yet." They say what is wrong. A test refuses any refusal that passes a sentence as the feature name.

Added

- `docs/MAC_OPEN_CHECK.md` and a release step for the Excel for Mac open check. `tools/check_release.py vX.Y.Z --notes FILE` refuses release notes that leave out the Excel for Mac and Windows results.

## 0.18.4 - 2027-01-02

Version 0.18.3 was tagged but never published, because this bug was found first. Its changes are in 0.18.4.

Fixed

- **`refresh` removed the item list of slicer fields.** For a field that a slicer uses but that is not on the axes of a pivot, `refresh` wrote `<pivotField showAll="0"/>` and dropped the items the slicer points into. Excel can fail to open such a file. Files with slicers refreshed by 0.18.0 to 0.18.2 can be damaged this way; refreshing them again with 0.18.4, or rebuilding them, puts the lists back. Every refresh now writes the full item list, with the slicer's selection as hidden items, for every field of every connected pivot.
- `check` reports a slicer field without items on a connected pivot as a problem, so `check` and `check --strict` fail for a file Excel cannot open.
- `check` warns when a file has fewer charts or slicers than xlpivot saved it with, which is what loading and saving it with openpyxl does.
- Charts of one dashboard source can group dates by different levels. They share one cache with every level.
- KPI tiles take `filter_values` and `hide_items`. A tile cannot filter a field that is also a slicer.
- The chart, slicer and dashboard fixes of 0.18.3: value axis room for data labels, a Quarter slicer in the finance example, and the openpyxl note in `llms.txt` and the skill.

Added

- A random group of charts and slicers (data labels and formats, axis titles and ranges, legends, slicers on fields on and off the axes), each file built and then refreshed with no change, a changed amount and a new item, in the random audit and in the Windows check.
- `tools/mac_open_check.py` opens files in Excel for Mac and reports any that Excel will not open cleanly.

## 0.18.3 - 2027-01-02

Fixed

- The value axis of a clustered column or bar chart with data labels leaves room past the longest bars, with round axis limits, so a label no longer runs into the category names or the chart's edge.
- The finance example dashboard slices on a `Quarter` column instead of the grouped months, because Excel for Mac always lists the items it adds around a grouped date. README and LIMITS say so.
- `llms.txt` and the skill say not to load and save a dashboard with openpyxl.

## 0.18.2 - 2027-01-02

Fixed

- Chart legends are written as not overlaying the plot, so a legend at the bottom no longer covers the axis labels or the axis title in Excel.
- A bar or column chart with negative values keeps its fill (Excel painted negative bars white) and draws the category names at the edge of the chart, away from the bars and their labels.
- A slicer on a grouped date no longer lists the `<date` and `>date` items Excel adds around the range. They are marked as having no data and the slicer hides items with no data.
- `refresh` leaves the sheet of a pivot as it was when the pivot's cells did not change, also when numbers differ only by rounding or are stored as an integer or a float. A Genie Code finance report is a test: changing one amount of one source no longer rewrites the sheets of pivots on the other sources.
- The example dashboards are rebuilt with these fixes.

## 0.18.1 - 2027-01-01

Fixed

- `refresh` no longer stops on a dashboard or any file with slicers when a new item appears in a slicer field (a new entity, cost center, account or year). The slicer cache and the hidden items of every connected pivot are rewritten: an item that stays keeps its selection, a new item is selected when every item was selected and left out when the selection was partial (measured in Excel for Mac), and an item that is gone leaves the slicer. Timelines are still not rewritten.
- `check`, `refresh` and `build` no longer print openpyxl's "Slicer List extension is not supported and will be removed" for a file with slicers. xlpivot never re-saves with openpyxl.
- `refresh` leaves the sheet of a pivot byte for byte as it was when that pivot's cells did not change, and no longer rewrites them in equivalent XML.
- A chart's pivot source names the real output file, as Excel writes it, instead of `Book1.xlsx`.
- The README and LIMITS say that loading and saving a dashboard with openpyxl drops its slicers and charts, and point to `xlpivot build` and `xlpivot refresh`.
- The random audit adds a new category item before refreshing a random dashboard, and the Windows check's dashboard group opens those refreshed files.

## 0.18.0 - 2027-01-01

Dashboards, pivot charts and slicers

- A `dashboard:` section in a report spec builds a Dashboard sheet (title banner, KPI tiles, charts, slicers, links, print setup), a Pivot data sheet and a styled data sheet per source. Themes `ocean`, `slate`, `forest`, `mono` or custom colours with a 4.5:1 contrast check. The section is validated before anything is written and errors name their line.
- `xlpivot.add_chart(ws, info, kind=...)` adds a pivot chart (column, bar, line, pie). Options: axis titles, legend position, data labels with content, format and position, gridlines, stacked and percent grouping, axis range and format, label rotation, gap width, markers, smoothing, font size and colours.
- `xlpivot.add_slicer(ws, info, field)` adds a slicer that filters every connected pivot and chart, including a grouped date field.
- KPI tiles are `GETPIVOTDATA` formulas with stored values. `xlpivot check` compares each tile with its pivot, and `xlpivot refresh` updates it.
- `add(..., group_unused=True)` gives a pivot a date grouping it does not use on an axis, so that all pivots of a source can share one cache.
- `refresh` keeps charts and slicers, carries the slicer cache id, and refuses a refresh that would change the items of a slicer field.
- The random audit builds random dashboards and checks each tile against a calculation from the source rows, one cache per source, every slicer reaching every pivot, and a refresh after a data change. The Windows check has a `dashboard` group that also selects an item in each slicer through COM and checks every connected pivot and chart.

Other

- `xlpivot.autofit(ws, cells=None)` is public: it fits the columns of any openpyxl sheet or range to what the cells show, with the rules of the pivot columns (number formats, bold and indent, at least 8, at most 60, widen only). It returns the columns it widened. The module `xlpivot.autofit` is now `xlpivot.widths`; it was internal.
- Report titles (`title:` of a sheet in a spec) are bold at 14 pt, and the first row is 22 points high.
- Pivots on one source can group a date field differently. Each grouping gets its own pivot cache over the same data sheet, so no second data sheet is needed. Before, the second pivot was refused.
- `PivotInfo` (from `add` and `build_report`) has the ranges of the filter cells, the row labels, the values, the grand total row and column, and the data cells of each value field.
- The random audit builds several pivots per source with mixed grouping and compares each with the same pivot built alone. The Windows check has a `caches` group for the same files.

## 0.17.3 - 2027-01-01

Documentation only. The code does what 0.17.2 does, so that the PyPI page matches the README.

- README: a finished pivot as Excel for Mac opens it, right after the one-line description.
- README: the roadmap lists 0.16 and 0.17 in version order, drops what 0.17 delivered from "Next" (more row fields, choosing filter items, more value fields) and adds the dashboards plan.
- The helpers in `xlpivot.frame` (other than `from_dataframe` and `from_spark`) say in their docstrings that they are internal and may change in any release, and point to `xlpivot.build_report` with `{"frame": df}` sources for several pivots from DataFrames.
- `llms.txt` and the agent skill have a "Several pivots from DataFrames" example that runs in the tests, and the skill's limits are current (six row fields, ten value fields, any number of filter fields).
- README: "What is supported" gives the current limits (six row fields, two column fields, ten value fields, any number of filter fields) and says that a date column works on any axis and can be grouped.

## 0.17.2 - 2027-01-01

Fixed

- A pivot built with `filter_values` or `hide_items` was named after a field (the last one checked) instead of the name you gave it. This affected `add`, `from_dataframe`, `xlpivot build` (`--name` was ignored), spec files and `xlpivot-mcp`. A second pivot with choices ending on the same field was then refused with "The workbook already has a pivot named ...". The name you give is now the name of the pivot.
- Files written by 0.17.0 and 0.17.1 with choices have a pivot named after a field, for example `Region`. They still work: `check` and `refresh` read them as before, and renaming the pivot in Excel is fine.

Changed

- The random audit asserts the stored name of every pivot, which it did not do before. Ruff now also checks for a loop that reuses an argument name (PLR1704).

## 0.17.1 - 2027-01-01

Fixed

- A chosen or hidden blank, true/false or date item is now checked and refreshed like any other item. Before, `check` reported such a pivot as "not checked", so `xlpivot check --strict` failed on a valid pivot.
- `TRUE`, `FALSE` (any case) and `(blank)` now name true, false and blank items in text, so the command line, spec files and `xlpivot-mcp` can choose them. The message for an unknown item lists these spellings.
- A single chosen date is written in the filter cell as a date with the column's date format, as Excel shows it after a refresh. It was written as text, which the Windows check caught as a changed cell.
- CHANGELOG date of 0.17.0: 2026-12-31, the date of its tag.

Changed

- `tools/check_release.py` runs first in the release workflow. It stops a release whose tag is not the package version, or whose CHANGELOG heading date is not the tag's date.
- CI runs `coverage report --fail-under=97` as its own step, so the gate fails the job. Every module is at 97 percent or more (98.6 percent in total). New tests cover number and date formats in the width calculation, file-reading errors, refusals when refreshing odd files, and the MCP start-up. Unused helper code in `compute.py` is removed.
- The Windows check builds 13 more files at the largest sizes: chosen and hidden blank, true/false and date items, typed as values and as text.

## 0.17.0 - 2026-12-31

Added

- Choose filter values and hide items. `filter_values={"Entity": "US"}` or `{"Entity": ["US", "UK"]}` picks the items a filter shows, and `hide_items={"Account": [7400]}` hides items of a row or column field. Totals, subtotals, percent options and grouped dates count only the items that stay, as Excel shows them. The same options exist as `--filter-value FIELD=ITEM[,ITEM]` and `--hide FIELD=ITEM[,ITEM]`, as spec keys and in `xlpivot-mcp`.
- An unknown item is refused with the items found: "Entity has no item 'USA'. Items found: US, UK." Hiding every item of a field, or a choice that leaves no records, is refused.
- `check` models the choice, and `refresh` keeps it. When a chosen or hidden value has left the data, `refresh` drops it and adds a note, as Excel does.
- Any number of filter fields. Excel references with 3, 5 and 8 filters match.
- Up to 6 row fields and 10 value fields in every layout, with grouped dates counting as their levels. Column fields stay at 2: Excel adds a subtotal column per outer field and xlpivot models only the outermost.
- The Windows check builds files at the new maximums and with chosen values and hidden items (group `max`).

Changed

- `hide_items` on a grouped date field, and `filter_values` or `hide_items` with `sort_by_value`, are refused. See docs/LIMITS.md.

## 0.16.0 - 2026-12-31

Added

- Column widths that fit. `add`, `from_dataframe`, `from_spark`, `xlpivot build` and spec files now widen each pivot column to what it shows: numbers as their number format prints them (a currency total no longer shows `########`), labels, the filter cells, the indent and expand buttons of the compact layout, and bold totals. Minimum 8, maximum 60 characters. It only widens, so a column that is already wider keeps its width. The widths were checked against what Excel for Mac sets when it refits the same pivots. `autofit=False` (`--no-autofit`, `autofit: false` in a spec) leaves the widths alone and turns Excel's "Autofit column widths on update" off, so Excel keeps them after a refresh.
- `refresh` applies the same widths, and keeps a pivot written without autofit as it was.
- The `Data` sheet that `from_dataframe`, `from_spark`, `xlpivot build` and spec files write has fitted column widths and a frozen header row.
- A dict spec can take a DataFrame as a source: `{"sales": {"frame": df}}`.
- In a spec, `at` is optional. A pivot without it goes in column A: the first one at row 3 (lower when it has filters), the next ones below the one before with two empty rows between.
- README: a Recipes section and a Public API paragraph (the names in `xlpivot.__all__`).

Changed

- The message for a target with no room for the filters now says how many rows they need and which row to use: "2 filter fields need 2 rows above the pivot, plus one empty row. Put the target in row 4 or lower, for example A4. It is in row 2."

## 0.15.2 - 2026-12-31

Fixed

- `xlpivot build` no longer writes over its own source. `-o` must end in `.xlsx`, and it is refused when it is the source file (the same path, another spelling or a hard link). When `-o` replaces another existing file the command says "Replaced <file>." (and `--json` has `replaced`). A spec file's output may not be one of its source files either, and `-o` with a spec file must end in `.xlsx`.
- A row with no value in any column now stops a DataFrame, CSV or Spark build with a message that says how to drop such rows. A fully empty last row is still left out.
- A YAML merge key (`<<`) in a spec gives "anchors, aliases and merge keys (&, *, <<) are not allowed in a spec" with its line, not a parser message.

Changed (`xlpivot-mcp`)

- Every tool parameter has a description with an example in the tool schema, and `values` accepts either a list of `"Revenue:sum:currency"` strings or a dict such as `{"Revenue": "sum"}`.
- `describe_source` marks a text column whose values all look like dates with `looks_like: "date"`, and says to pass it in `parse_dates`.

Other

- More tests for spec errors and MCP errors: `report.py` and `mcp_server.py` are above 95% coverage, and the coverage gate is back at 97%.
- CI checks the format of `examples` as well.

## 0.15.1 - 2026-12-31

Changed

- The `xlpivot-mcp` tools return paths relative to `--root`, and their error messages no longer contain the absolute path of that folder, so an assistant sees nothing of the file system outside what it needs.

## 0.15.0 - 2026-12-30

Added

- `xlpivot build report.yml` and `xlpivot.build_report("report.yml")` build a workbook with several pivots on several sheets from a spec file (or a dict). The spec lists sources (a CSV, parquet or Excel file, or a Spark table), sheets with an optional title, and pivots that take every option of `add`. The whole spec is checked before anything is written, and each error names its path and line, for example `sheets[0].pivots[1].values (line 14): the source 'usage' has no field 'Costs'`. Needs `xlpivot[yaml]`.
- `xlpivot-mcp`, an MCP server (stdio) in the `xlpivot[mcp]` extra, with the tools `describe_source`, `build_pivot` and `check`. It works only inside the folder given with `--root`, refuses paths outside it, never deletes, and never overwrites without `overwrite`.
- An agent skill at `integrations/skill/xlpivot/SKILL.md`, an `llms.txt` at the root of the repository, and a README section "For AI assistants" with the configuration for Claude Desktop and Claude Code.
- `examples/reports` has a cost report and a sales report, with their data and the workbooks they produce.
- In a spec file, source paths and `output` must stay inside the spec's folder (symbolic links followed), and YAML anchors and aliases are refused. Pass `allow_outside_base=True` (`--allow-outside-base`) to allow other paths.
- The Windows Excel check also builds and checks the two example reports.

## 0.14.0 - 2026-12-31

Added

- `xlpivot build SOURCE ... -o report.xlsx` builds a pivot table from a `.csv`, `.parquet` or `.xlsx` file, with options that mirror `add` (`--rows`, `--columns`, `--values Revenue:sum:currency`, `--filters`, `--layout`, `--sort`, `--sort-by-value`, `--group-dates`, `--show-as`, `--no-subtotals`, `--no-grand-total-row`, `--refresh-on-open`, `--parse-dates` and more). The exit code is 0 when the pivot is current, 1 when it is not, and 2 for an error.
- `xlpivot.from_spark(df, path, ...)`. It counts the rows first and refuses a table with more than 1,048,575 rows before collecting it. `Decimal` values stay exact until they are written, and dates and timestamps keep their types.
- `from_dataframe` accepts Polars DataFrames.
- Optional extras `xlpivot[parquet]` (pyarrow) and `xlpivot[polars]`. The core install still needs only openpyxl.
- The README starts with "Quick start without Python code" and shows `from_spark` writing to a volume.

Changed

- The Windows Excel check compares Excel's numbers after the refresh with the numbers stored in the file, for every file. Before, the 34 files that refresh on open were compared with Excel's own refresh only. A fourth control, a refresh-on-open file with a wrong stored number, must come out different. The check now covers 418 files, and all 418 came out the same on Excel 16.0 build 20625 (Windows 11 on Arm).
- CI builds the Windows check files on Linux and tests the check's comparison functions, so the release tools cannot break unseen.

## 0.13.2 - 2026-12-30

Added

- A Windows Excel check that runs before every release: `tools/windows/run_windows_check.sh` opens 411 xlpivot files in Excel for Windows (Windows 11 on Arm, Excel 16.0 build 20625), refreshes every pivot and compares the cells. All 411 came out the same. Three control files show the check can fail. See `docs/WINDOWS_CHECK.md`.

Changed

- The README and `docs/LIMITS.md` say that releases are checked in Excel for Mac and Excel for Windows. The package itself is unchanged.

## 0.13.1 - 2026-12-26

Fixed

- `xlpivot check` called files written by 0.6.0 to 0.12.0 stale in the outline, tabular and classic layouts when only the header captions differed. 0.13.0 writes field names in those header cells, where earlier versions wrote "Row Labels", "Column Labels" or left a cell empty. `check` now accepts both styles, so `xlpivot check --strict` passes on untouched older files. The 0.13.0 entry said earlier files still check as current, which was not true for some of them.
- `xlpivot.refresh` on such a file rewrites only the header cells ("Row Labels" becomes the field name, an empty cell becomes "Values" or a column field name). The body of the pivot does not change, apart from a float that is now summed exactly in a 0.6.0 file.
- A refused `add` with a text target such as `"New!A3"` no longer leaves the new sheet behind. A cell outside the sheet, such as `"New!ZZZ9999999"`, raises `PivotValidationError` instead of a `ValueError` from openpyxl.
- The README block formatting agrees with `ruff format`, and ruff is pinned in the dev extras so local and CI formatting match.

## 0.13.0 - 2026-12-25

Changed

- The outline, tabular and classic layouts were compared with 56 pivots Excel for Mac built itself, and now match them cell for cell and in the pivot definition. Three things changed to match Excel: the header cells show the field names instead of "Row Labels" and "Column Labels" (the column field names run across the top row, followed by `Values` when several values share the columns), every pivot field carries `compact="0"` (and `outline="0"` in tabular), and the pivot element carries `compactData="0"` without `outlineData` in tabular and classic. Files written by earlier versions refresh with new header captions only (see 0.13.1: check also accepts the old captions).
- `values_on_rows` works in the outline, tabular and classic layouts, for the shapes the references cover: exactly two value fields, at most one column field, no filter field, and no sorting or `show_values_as`.
- The classic layout works with several values and no column field.
- A text target such as `"Summary!A3"` creates the sheet when it does not exist, after the source sheet.
- A grouped date field that pushes the row or column fields over the limit gets a message that names the fields the grouping created.
- The refusal message of `refresh` for files with charts, slicers or macros points to `refresh_on_open=True`.
- `add`, `from_dataframe`, `save`, `refresh` and `check` have complete docstrings, and a test fails when a parameter is missing from its docstring.
- The README has an "On Databricks" section, and the PyPI documentation link points to the README.


## 0.12.0 - 2026-12-25

Added

- `group_dates` groups a date field by years, quarters and months in the compact layout, as a row or column field. Each level becomes a field of its own, like Excel's `Years (Date)`, and the cache carries Excel's group items and date range. Checked against 17 pivots Excel for Mac built (every combination of the three levels, a column field, a second row field before and after the date, two values, grand totals off, and three date ranges), and by Excel refreshing 15 files xlpivot wrote (unsorted source dates, subtotals off, bottom subtotals, values on rows, Show values as, a filter, an average) with no cell changes.
- `xlpivot.check` and `xlpivot.refresh` read the grouping back from a file.
- The random audit run groups dates and compares the result with an independent calculation. Those pivots are left out of the LibreOffice comparison, which does not reproduce date grouping.

Notes

- The two end items Excel keeps in each level (`<2/10/23`, `>1/1/25`) are written in the US date style, as Excel writes them in an English workbook. They never hold data. Excel rewrites them in your own locale when it refreshes the pivot.
- Still refused: grouping as a filter field, in the outline, tabular and classic layouts, more than one date field, a date column with blanks or times of day, sorting a grouped field, grouping by days, weeks or hours, and grouping numbers.


## 0.11.0 - 2026-12-25

Added

- `show_values_as` no longer refuses a pivot whose total is zero or empty. Cells that divide by a zero or empty total hold the error value `#DIV/0!`, and a group with no numbers over a usable total shows 0, as Excel does. Before, one column with no sales yet refused the whole pivot. Checked against 17 pivots Excel for Mac built (a column with no numbers, a column of zeros, a row with no numbers, a zero total, for the three options, with average, and with two row fields), and by Excel refreshing 10 files xlpivot wrote with no cell changes.

Changed

- The development status is now "Beta" (classifier and README). Excel for Windows checks are still in progress.


## 0.10.1 - 2026-12-25

Fixed

- `show_values_as` is fast on large sources. 0.10.0 aggregated the total, column or row again for every cell, so a percent pivot with 50 regions by 200 products as rows and 30 day columns over 200,000 rows took about ten minutes to build. Each group is now aggregated once, and the same pivot builds in 2 s. A test builds, checks and refreshes a percent pivot over 100,000 rows with time limits.

Changed

- The README says how long a 200,000-row source takes, and the roadmap lists choosing filter items, grouping dates, calculated fields, top 10 and value filters, and more than four value fields. docs/LIMITS.md lists the filter and top 10 gaps.

## 0.10.0 - 2026-12-25

Added

- `show_values_as` for the options percent of grand total, percent of column and percent of row. Excel divides each cell by the same aggregate of the grand total, the column or the row, so an average is divided by an average. A group with no numbers shows 0, and the cells use `0.00%` unless the value field has its own format. Checked against 41 pivots Excel for Mac built (all three options with one and two row fields, one and two column fields, grand totals off, several values, a filter, values on rows, sum, count, average, min and max, negative values, blank cells and combinations with no source rows), and by Excel refreshing 15 files xlpivot wrote in every layout, with no cell changes.
- `xlpivot.check` and `xlpivot.refresh` read the option back from a file.
- The random audit run builds pivots with `show_values_as` and compares them with an independent calculation.

Changed

- A request where the total is zero or empty is refused, because Excel shows `#DIV/0!` there. Sorting by value together with `show_values_as` is refused.
- Running totals, differences, rank and index in a file are reported by `check` as "not checked", as before.


## 0.9.0 - 2026-12-25

Added

- `values_on_rows=True` works with two or three row fields and with one or two column fields, as well as the single row field of before. Outer row items list after their group, with one subtotal row per value (`East Sum of Revenue`) and one total row per value at the bottom, as Excel does. Checked against 7 pivots Excel for Mac built (two and three row fields, one and two column fields, with and without grand totals), and by Excel refreshing 13 files xlpivot wrote (subtotals off for all or one field, top and bottom position, three row fields, a filter, an average and a maximum, four values, a custom row header, grand totals off).
- Random pivots in the long audit run now reach these shapes, and match the independent calculation and LibreOffice.

Changed

- `values_on_rows` with one value field, or with no row field, is refused with a clearer message. It stays unavailable for the outline, tabular and classic layouts, which still need Excel reference files.


## 0.8.0 - 2026-12-25

Added

- A date field can be a column field, a filter field, or any row field (first, second or third), not only the single row field. Repeated days, blank dates and dates with a time of day work in every position. Checked against 15 pivots Excel for Mac built over a source with a Date column (column, filter, second row field, date first, repeated days, blank, times of day, two filters, with a column field, two values), and by Excel refreshing 15 files xlpivot wrote.
- Subtotal titles for a date item (`2024-01-04 Total`) are written in the source column's number format, as Excel does. 24 number formats were compared with Excel for Mac, covering date, time, weekday, month name and 12 hour formats.

Changed

- Date labels in a column field use the number format of the source column. In the compact layout, date labels of a second or third row field are indented one step per level, as Excel does.
- Elapsed time formats such as `[h]:mm` are refused when a date appears in a subtotal title, with a plain message.


## 0.7.0 - 2026-12-25

Added

- A group with no numbers no longer stops the pivot. When every value of a group is blank, the cell is empty for `sum`, `count`, `average`, `min` and `max`, and subtotals and grand totals come from the other groups. Before, `average`, `min` and `max` refused the whole pivot, so any source with a blank value cell could hit it. Checked against 21 pivots Excel for Mac built over the same data with cleared cells (rows, a column field, two row fields, and a column that is blank throughout), and by Excel refreshing 15 files xlpivot wrote.

Changed

- Sorting by value still needs a number for every item, and says so in a plain sentence.

## 0.6.1 - 2026-12-25

Fixed

- A target cell in another workbook than the source is refused. Before, the pivot went into that workbook with a cache that pointed at a sheet that was not there.
- `from_dataframe` refuses sheet names Excel cannot open: longer than 31 characters, with `[ ] : * ? / \`, starting or ending with an apostrophe, empty, or `History`. Two names that differ only in case count as the same sheet.
- On/off options (`grand_total_row`, `grand_total_column`, `classic`, `values_on_rows`, `repeat_item_labels`, `refresh_on_open`) accept only `True` or `False` (and numpy's bool). `"no"` used to switch a total on.
- `refresh` checks `out` before it starts: a folder or a missing folder gives a plain error that names the path. A file with no pivots is copied to `out` unchanged, so `out` always exists after a successful call.
- `check` and `refresh` raise `PivotFileError` for a file that is empty, not a zip, or a folder, with a plain message, in place of `BadZipFile` or `IsADirectoryError`. The command line says the same.
- `currency_symbol` must be non-empty text of up to 10 characters without quotes, whether or not a currency format is used.
- `columns=None`, `filters=None`, `style=None`, `subtotal_position=""`, a nested list as a field name and `save(None, path)` raise a plain error in place of a Python `TypeError` or `AttributeError`.
- `layout`, `subtotal_position`, `subtotal_function` and `style` accept any case, as aggregations and number format shortcuts already did.
- The text format `@` is refused for value fields, with the same kind of hint as date codes.
- Refusals that will not change (formulas in the source, error values, text over 255 characters, true/false mixed with other values, `sum`, `average`, `min` and `max` of true/false values) no longer end with "yet".
- The note about rows below the saved range names the real file: `xlpivot refresh report.xlsx`.
- Sorting by value that the pivot shape does not allow, or an item with no numbers, gives a plain sentence and tells you to sort by name.
- `sum` and `average` add floats exactly (`math.fsum`), so `add` and `refresh` write the same number for the same data, whatever the order of the rows. Before, a total could change in the last digit after a refresh.
- The README no longer says a descending sort is left alone by `refresh`, and lists what was delivered in 0.2 to 0.6. The title of `docs/LIMITS.md` has no version.

Added

- Tests that run every README code block, and a fixed-seed random run of about 100 pivots and 60 sorted pivots, checked against an independent calculation, in the normal suite. A scheduled workflow runs 2,000 random pivots and sends 260 of them through LibreOffice.
- A table of bad arguments, tested so that each one gets a `PivotError` and none is silently accepted.
- The CI `wheel` job installs the wheel on Python 3.10 and 3.13 and runs an example from the installed package.

## 0.6.0 - 2026-12-24

Added

- `sort` and `sort_by_value` in `add()` and `refresh()`: ascending or descending order of the items of a row or column field, and of a single row field by its total. Checked against pivots Excel for Mac built and sorted over the same data, including blanks and ties.
- `check` and `refresh` read the sort back from a file, so sorted pivots are checked and keep their order after a refresh. Before, a pivot sorted in descending order was reported as not checked.

## 0.5.0 - 2026-12-24

Added

- True/false values in the source are supported as row, column and filter fields, and with `count`. The pivot shows them as TRUE and FALSE, FALSE first, as Excel does. The cache holds them as boolean items. Checked against pivots Excel for Mac built over the same data, including a blank cell in the column.
- `from_dataframe` keeps booleans as true/false cells, not the text True and False.

Changed

- A column that mixes true/false values with text or numbers is refused. `sum`, `average`, `min` and `max` of a true/false field are refused with a hint to use `count`.

## 0.4.1 - 2026-12-24 (tagged, not published; its changes are in 0.5.0)

Added

- `xlpivot check --strict` exits 1 when a report has a warning, such as rows below the saved source range, even if every pivot is current. In `--json`, `ok` follows `--strict` and `warnings` lists the notes.

Fixed

- Differences in `check` show dates as ISO text (`2026-01-01`, or `2026-01-01 10:30` with a time), in the text and the JSON output, not as Python `datetime` objects.
- The note about rows below the saved range names the command: "Run `xlpivot refresh FILE` (or xlpivot.refresh in Python) to include it."
- Every note in a `refresh` report starts with a capital letter and ends with a full stop.

## 0.4.0 - 2026-12-24

Added

- The `xlpivot` command, also available as `python -m xlpivot`: `xlpivot check FILE...` and `xlpivot refresh FILE [--out OUT] [--no-extend]`, with `--json` for machine-readable output. Exit code 0 when every pivot is current or refreshed, 1 when any pivot is stale, not checked or not refreshed, and 2 for an error, including any unexpected failure.

## 0.3.4 - 2026-12-24

Fixed

- The message for a refresh that lost images says how to fix it: `pip install 'xlpivot[images]'`.
- `check` says "include it" when one row is below the saved range, and "include them" for more.

## 0.3.3 - 2026-12-24

Fixed

- `refresh` and `check` find the rows under a worksheet source by reading the cells that exist, not by testing every cell of the range the file names. A file that names a huge source range, such as `A1:XFD1048576`, made `refresh` run for a very long time. A source range that is missing, reversed or outside the sheet is reported as "not refreshed".

## 0.3.2 - 2026-12-24 (tagged, not published; its changes are in 0.3.3)

Fixed

- `refresh` refuses a file that holds images when Pillow is not installed, because openpyxl would drop them without a word. After saving, it compares the image count, and leaves the file as it was if any image was lost. `pip install 'xlpivot[images]'` installs Pillow.
- `refresh` follows a worksheet source when it shrinks. Deleting or clearing rows at the end of the data no longer stops the refresh. A cleared row inside the data is still reported as empty.
- `refresh` leaves a pivot with formatting set in Excel (`formats`, `conditionalFormats`, `chartFormats`) as it is and reports why, because a rebuilt pivot would lose that formatting.
- The messages for files that `refresh` refuses read as sentences. They are raised as `RefreshRefused`, a subclass of `UnsupportedPivotFeature`, so existing handlers keep working.
- `check` notes when data continues below the saved source range, for example after rows were appended, and says to run `refresh`. The status stays "current". `CheckReport.warnings` lists the notes.
- The dates of 0.2.1 to 0.3.1 in this file are corrected. They were all released on 24 December 2026.

## 0.3.1 - 2026-12-24

Fixed

- `refresh` restores a pivot's old cells exactly when it has to leave a pivot as it was, including text that starts with `=`, which was restored as a formula.
- `refresh` no longer loops over every cell of the area named in a pivot's location. A file with a location such as `A1:XFD1048576` made it run for a very long time. A location that is empty, or outside the sheet, is reported as "not refreshed".

## 0.3.0 - 2026-12-24 (tagged, not published; its changes are in 0.3.1)

Added

- `xlpivot.refresh(path, out=None, extend_source=True)` recalculates every xlpivot pivot in a file from its current source, without Excel. It rewrites the cache and the cell values, resizes the pivot when the source grew (a worksheet range grows down, a table follows the table), and returns a report like `check`. A pivot it cannot model, or that would grow into occupied cells, is left as it is and reported as "not refreshed", with the reason. A file with charts, shapes, slicers, macros, external links or formulas is refused and left untouched.

## 0.2.3 - 2026-12-24

Fixed

- `from_dataframe` and `xlpivot.save` write to a temporary local file and copy it to the path. Saving an .xlsx straight to a Unity Catalog volume (`/Volumes/...`) failed with `OSError: [Errno 5]`.
- `from_dataframe` has `target=None` by default, which means `A3`, one row lower for each filter after the first. With two filters the default `A3` was too high.
- A number format may contain the word `General` in any section, for example `General;[Red]-General`.

## 0.2.2 - 2026-12-24

Added

- `xlpivot.from_dataframe(frame, path, rows=..., values=...)` writes a pandas or Spark DataFrame to a `Data` sheet, adds a pivot and saves the file in one call. Text that starts with `=` stays text on the `Data` sheet.

Fixed

- A number format that holds date or time codes (`y`, `m`, `d`, `h`, `s`, `AM/PM`, `A/P`) or other letters outside double quotes is refused, with the nearest shortcut as a hint. Text in double quotes, anything in square brackets, and escaped characters are ignored, so `0.0 "units"`, `[Red]#,##0` and `[$€-x-euro2] #,##0.00` still work. `General` and `@` are accepted.
- A formula in a header cell of the source is refused. It was read as a field name.

## 0.2.1 - 2026-12-24

Fixed

- A number format given as letters only, such as `"money"` or a misspelled shortcut, was written as an Excel format code and showed dates. It is now refused with a hint, such as "Did you mean 'currency'?". The shortcuts `currency`, `number`, `number2` and `percent` are no longer case sensitive. `"General"` and real format strings are accepted as before.
- `xlpivot.check` reported a file as stale when openpyxl had dropped the repeated item labels while saving it again. It now reports "not checked" and gives the reason.

Changed

- README and `docs/LIMITS.md` say that repeated item labels do not survive an openpyxl re-save, and what the Excel for Mac checks covered.
- `docs/DECISIONS.md` is now a set of design notes.

## 0.2.0 - 2026-12-24

Added

- `decimal.Decimal` in the source, converted to float. NaN and infinities raise `PivotValidationError`.
- Number formats on value fields: `("Revenue", "sum", "currency")`, the dict form `{"Revenue": ("sum", "currency")}`, the shortcuts `currency`, `number`, `number2` and `percent`, any Excel format string, and `currency_symbol`.
- Row fields 0 to 3, column fields 0 to 2 and value fields 1 to 4 in any combination, `values_on_rows=True`, and a pivot with no row field.
- `subtotals` as `True`, `False` or a dict by field name, for row and column fields. `subtotal_position` and `subtotal_function="default"`.
- `layout` (`"compact"`, `"outline"`, `"tabular"`), `classic=True` and `repeat_item_labels=True`.
- `row_header_caption` and `column_header_caption`.
- `check` models all of the above.

Changed

- Fixed: text that starts with `=` in a row, column or filter item is written as text, not as a formula.
- A tuple in `values` with three elements is now `(field, aggregation, number format)`. It was an error before.

Migration: nothing written for 0.1 changes. The same calls give the same files. `subtotals=False` still turns off the subtotal of the outer row field with two row fields, and now also of every other field that has something under it.

Not in 0.2.0: sorting in descending order, subtotal functions other than the default, true/false values in the source, date grouping and "show values as". They stay on the roadmap.

## 0.1.4 - 2026-12-21

- README: why xlpivot exists, badges, a `values` list example, the tested platforms, and how to report a problem.
- Add `SECURITY.md`, `CONTRIBUTING.md`, issue templates and a Dependabot configuration for GitHub Actions.
- PyPI metadata: more keywords, a Documentation and a Source link, and an audience classifier.
- The release workflow installs the built wheel in a clean environment and imports it before it publishes.

## 0.1.3 - 2026-12-21

- `check` reads a source worksheet's bounds without creating cells, edits workbook XML with an XML parser, refuses files with duplicate part names, and stops reading when a part or the whole file unpacks to too much, and refuses compression methods that Excel files do not use.

## 0.1.2 - 2026-12-21 (not published, included in 0.1.3)

- Write `createdVersion="8"`, the value Excel writes for a pivot built through its menus. The macro-built references had 5, and nothing else differed. A pivot built through the menus also gives a date row label the source column's number format, as xlpivot does.
- A group with no values at all now shows an empty cell for `sum` and `count`, not 0. Excel does the same after a refresh.
- Text that differs only in case ("East" and "east") is now one item, as Excel groups it. The first spelling stays.
- `check` reports "not checked" instead of "stale" for pivots with a renamed header, tabular layout, descending item order or values laid out down the rows.
- Refuse a pivot that would overlap an Excel table, because Excel does not allow that.
- Include the golden test data in the source package, so its tests pass, and run the tests from the unpacked source package in CI.
- Refuse a pivot that would overlap merged cells.
- `values` also accepts a list of `(field, aggregation)` pairs, so one field can have two aggregations.
- Clear errors for a pivot name that is not text or holds a control character, for values of the wrong shape, and for a text target with an unknown sheet or a cell range.
- A worksheet source ignores empty rows and columns at the end of the used range.
- Adding a pivot that is refused no longer adds number formats to the workbook.
- `check` is about six times faster on large files, and reports "not checked" for renamed totals captions, renamed items and items in a different order.
- Pin openpyxl to 3.1.x.
- The release workflow runs ruff, mypy and the tests before it builds. CI runs the LibreOffice tests.
- Hints on source errors say how to leave a column out.

## 0.1.1 - 2026-12-21

- Docs: release status and install instructions.

## 0.1.0 - 2026-12-21

- Add `xlpivot.add` for one or two row fields, up to two column fields, one or more value fields and up to two filter fields.
- Support a date column as the row field, two row fields with subtotals on or off, two column fields, two filter fields, and a column field with two value fields. Each layout is compared with a pivot saved by Excel.
- Sources: a worksheet's used range, an explicit range, or an Excel table.
- Pivots on one source share one cache.
- Write the cell values as well as the pivot definition, laid out as Excel lays them out.
- Add `xlpivot.check` to compare stored values with the source.
- Raise `UnsupportedPivotFeature` for everything else. See `docs/LIMITS.md`.
- Write the extension elements Excel writes, so Excel does not add a "Values" header row when it refreshes a pivot with several value fields.
- Fix grand totals turned off: the bottom row and the right-hand column were swapped.
