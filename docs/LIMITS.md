# Limits of xlpivot

xlpivot writes a pivot only when it is sure the pivot is correct. Anything else raises
`UnsupportedPivotFeature`, and the error names the feature.

## What is supported

- Source: a worksheet's used range with a header row, an explicit range, or an Excel table by name.
- Fields: 0 to 6 row fields, 0 to 2 column fields, 1 to 10 value fields and any number of filter fields (Excel stacks them one to a row and has no practical limit). See the combinations below.
- Chosen filter values (`filter_values`) and hidden items (`hide_items`). The numbers, totals, percents and item lists are worked out from the items that stay, as Excel does.
- Aggregations: sum, count, average, min and max.
- Grand totals: on by default, each one can be turned off, in every layout.
- Subtotals: on or off for each row field and each column field. The last row field and the last column field have nothing to subtotal.
- Subtotal position: top (compact and outline) or bottom. Tabular is always bottom.
- Layouts: compact, outline, tabular and classic, with optional repeated item labels.
- Number formats on value fields, and header captions.
- Source values: text, numbers, `Decimal` (converted to float, so about 15 significant digits), dates, true/false values and blanks. A true/false column must hold only true/false values and blanks, and only `count` works on it. A date column works as a row, column or filter field, with repeated days, blanks and times of day. A date as a value field is not supported.
- Several pivots in one workbook, including several on one source. Pivots on the same source share one cache.

## Combinations

| Row fields | Column fields | Value fields | Notes |
|---|---|---|---|
| 1 to 3 | 0 to 2 | 1 to 4 | In every layout. |
| 0 | 1 or 2 | 1 | No row field needs a column field and one value. |
| 1 to 3 | 0 to 2 | 2 to 4 | `values_on_rows=True`, compact layout. In the outline, tabular and classic layouts: exactly 2 values, at most 1 column field, no filter, sorting or `show_values_as`. Subtotals of outer row fields always list after their group, one row per value, whatever `subtotal_position` says, as in Excel. |

Anything else raises `UnsupportedPivotFeature`.

## How each option was checked

Four kinds of check exist. A means Excel for Mac 16.110.2, driven by automation. B means LibreOffice, numbers only. C means the ECMA-376 specification only. D means Excel for Windows 16.0 build 20625 on Windows 11 Arm, driven by automation, described below the table.

| Option | A: Excel (automation) | B: LibreOffice | C: spec only |
|---|---|---|---|
| Compact layout, 0 to 3 rows, 0 to 2 columns, 1 to 4 values | XML and cells equal a pivot Excel built, for 12 shapes | yes | |
| Values on rows | XML and cells equal a pivot Excel built | | |
| Pivot charts (column, bar, line, pie) | Excel for Mac opened the files, bound each chart to its pivot and filtered it with a slicer; compared with charts Excel built. The Windows check confirms each chart has a series per value field and totals that match its pivot. | | |
| Slicers | Compared with slicers Excel built (cache, slicer, drawing and pivot parts). Excel for Mac filtered every connected pivot and chart. The Windows check selects an item through COM. | | |
| Dashboards | Excel for Mac opened and filtered them. The Windows check refreshes each one, compares the KPI tiles with the file, and selects slicer items. | | |
| Group dates by years, quarters and months | XML, cache fields and cells equal 17 pivots Excel built; Excel refreshed 15 files xlpivot wrote and changed no cell | | |
| No row field | XML and cells equal a pivot Excel built | yes | |
| Grand totals off | XML and cells equal a pivot Excel built | yes | |
| Subtotals off, per row or column field | Excel refreshed 10 files and changed no cell | yes | |
| Number formats | Excel built the pivot and the styles entry, and kept the format after a refresh | | |
| Header captions | Excel built the pivot, and a refresh changed no cell | | |
| Outline, tabular, classic layouts | Compared with Excel-written XML: cells and pivot definition equal 56 pivots Excel built (12 shapes in each layout, 8 more with values on rows). Excel refreshed 70 files xlpivot wrote and changed no cell. | yes | |
| Subtotal position bottom, top in outline | as above | yes | |
| Repeated item labels | as above | yes | |
| Values on rows in outline, tabular, classic | as above, 2 values, 0 or 1 column field | | |
| `refresh` | Excel refreshed 14 files that `refresh` had written (12 layouts and options, a table, a filter) and changed no cell | yes, three shapes after a source grew | |
| `Decimal` | not applicable, it becomes a float before anything is written | | |

Excel for Mac cannot create a pivot cache through AppleScript, so each of the 56 layout references starts from an Excel-made pivot over the same six fields. Excel widens its source to the 32 rows, and its item order is put in plain ascending order. Cache items are not compared, because the base pivot's order leaks into them. `createdVersion` and the namespace declarations are not copied (see docs/DECISIONS.md).

Check D runs before every release (see [WINDOWS_CHECK.md](WINDOWS_CHECK.md)). It opens 418 files in Excel for Windows: the Windows check pack (39), the 56 layouts compared with Excel for Mac, 18 layout grids, 17 grouped date cases, 7 values on rows cases, 58 show values as cases, 200 random pivots, 16 files written by 0.12.0 and 0.6.0, and 7 files made by `xlpivot build`. Excel loads every pivot, a refresh changes no cell, and after the refresh Excel's numbers equal the numbers stored in the file (for every file except the 16 older ones, which carry the older header captions, and Excel's own control). That last comparison matters for the files that refresh on open (41 of the 418 in the first run of this check), where Excel has refreshed the pivot before any cell can be read. Four control files prove the check can fail: a broken file is repaired or refused, two files with a wrong stored number (one of them refreshes on open) are reported as different, and a pivot built by Excel itself passes. D compares cells, not XML.

Not checked anywhere: the files listed for the by-eye check in the 0.2.0 release notes, because a repair message that does not block the file cannot be seen from automation.

## Not supported yet

The MCP server (`xlpivot-mcp`) builds one pivot per call from a `.csv`, `.parquet` or `.xlsx` file. It has no tool for spec files, refresh or deleting, and it speaks stdio only.

Spec files (`xlpivot build report.yml`, `xlpivot.build_report`) do not write charts, formulas, or any styling beyond the pivot style. Pivots that share a source must group dates the same way, so a pivot with `group_dates` needs its own source entry. A `table:` source needs Spark, which is available on Databricks.

These raise `UnsupportedPivotFeature`.

- More than six row fields, more than two column fields, more than ten value fields. Three or more column fields are not supported because Excel adds a subtotal column for every outer column field and xlpivot only models the outermost.
- `hide_items` on a grouped date field, and `hide_items` or `filter_values` together with `sort_by_value`.
- No row field with several value fields.
- `values_on_rows` with one value field, with no row field, or in the outline, tabular and classic layouts with other than two values, two column fields, a filter field, sorting or `show_values_as`.
- The classic layout with no row field.
- Subtotals at the top in the tabular layout. Excel does not offer it.
- `subtotal_function` other than `"default"`.
- Sorting by value for a pivot with more than one row field, a column field or several values, and sorting a filter field.
- A field used both as a row, column or filter and as a value.
- A date as a value field.
- Formulas in the source. Write the values first.
- Error values, times and durations in the source.
- Text longer than 255 characters in the source.
- Calculated fields and items.
- Choosing which items of a filter field show: a filter field always shows (All).
- Top 10, label and value filters.
- Grouping of numbers, and grouping of dates by days, weeks, hours or a custom range.
- Grouped dates as a filter field, in the outline, tabular or classic layout, for more than one date field, or when the date column holds blanks or a time of day.
- Sorting a grouped date field.
- "Show values as" options other than percent of grand total, column and row: percent of parent, running total, difference, rank and index.
- Several consolidation ranges.
- External, OLAP and Data Model sources.
- Slicers and timelines.
- Pivot charts.
- Editing an existing pivot. xlpivot only adds pivots.
- Standard deviation, variance and product.
- `.xls` and `.xlsb` files.

## Behaviour to know

- A workbook that is loaded again does not remember its earlier xlpivot caches. A new pivot added to a loaded file gets its own cache, even when it uses the same source. The file is valid, and Excel keeps the caches apart.
- A worksheet source ignores empty rows and columns at the end of the used range. Formatting alone does not count as data.
- openpyxl 3.1.x only. xlpivot uses some openpyxl internals, so a new openpyxl minor version is checked before the limit is raised.
- The source is copied when you call `add`. Add every pivot for one source before you change the source.
- The pivot cells hold the numbers as they stand at that moment. Excel recalculates them when you refresh the pivot. A refresh also picks up later changes to the source.
- Dates in a row field show with the number format of the source column, left aligned and indented one step for each level in the compact layout, as Excel does. Dates in a column field use the source format too. A date with a time of day is its own item, shown with the date format, as in Excel. A date that openpyxl or pandas wrote has the format `yyyy-mm-dd h:mm:ss`, so the labels show a time of 00:00:00. Excel shows the same when you build the pivot by hand. Set the source column's number format (for example `yyyy-mm-dd`) before you call `add` if you want dates only.
- Repeated item labels (`repeat_item_labels=True`) are stored in an extension that openpyxl drops when it loads a file and saves it again. Excel then stops repeating the labels at the next refresh. Add every pivot before you re-save with openpyxl, or rebuild the workbook. `xlpivot.check` reports such a file as "not checked" with the reason.
- The text format `@` is refused for value fields, because Excel would show the totals as text.
- A number format with date or time codes, or with letters outside double quotes, such as `"money"` or `"dd/mm/yyyy"`, is refused with a hint, because the totals would show as dates or text. Text in double quotes and anything in square brackets is ignored. Shortcuts are not case sensitive. `"General"` is accepted.
- `from_dataframe` refuses data and pivot sheet names Excel cannot open (over 31 characters, containing `[ ] : * ? / \`, starting or ending with an apostrophe, or `History`).
- `from_dataframe` writes one pivot, with the data on a `Data` sheet. Booleans stay true/false cells. A Spark DataFrame is collected to the driver with `toPandas`.
- `check` and `refresh` raise `PivotFileError` for a file that is not an Excel workbook, and `FileNotFoundError` for a file that does not exist. `refresh` on a file with no pivots copies it to `out` unchanged.
- `refresh` changes only the pivot table, cache definition, cache records and pivot cells of each refreshed pivot, and copies every other part of the zip byte for byte (charts, images, shapes, formulas, conditional formatting, tables, styles, slicers). It refuses a macro-enabled file (`vbaProject.bin`). It does not change column widths. Formulas outside the pivot keep their saved results until Excel recalculates them. A formula in the source range without a saved result stops that pivot from refreshing. Slicers keep their selection when items are added or removed: an item that stays keeps its selection, and a new item is selected only when every item was selected, as in Excel. A pivot that shares its cache with a pivot left as it is, or a cache that a timeline uses, is refreshed only when the shared items it points into did not change. A pivot it cannot model, or that would grow into occupied cells, is left as it is. Cells of the old pivot area that the new pivot does not use are removed. A worksheet source follows the block of data under its header, so it grows and shrinks at the bottom. A pivot with formatting set in Excel is left as it is. Text in the pivot is written as inline strings and the number format of a cell uses an existing cell style of the file; a file without one is refused before anything is written.
- Text that differs only in case is one item, as in Excel. The pivot shows the spelling that appears first in the source.
- `sort` works on row and column fields, and `sort_by_value` on a pivot with one row field, no column fields and one value field. Manual item order, sorting by a value inside a nested field or under a column field, and sorting a filter field are not written. `check` reports a pivot with those as not checked, and `refresh` leaves it alone.
- Item order follows a simple rule: numbers first, then text without regard to case, then blank last. Excel sorts with the language rules of your computer, so some accented text may sort differently after a refresh.
- A group with no numbers (every value blank) shows an empty cell for `sum`, `count`, `average`, `min` and `max`, as Excel does after a refresh. Subtotals and grand totals come from the other groups. Checked against Excel for Mac. Sorting by value still needs a number for every item.
- Column widths are estimates. xlpivot measures the text in the default font (Calibri 11), so another default font can be a character off. It only widens, and it fits the pivot area plus the filter cells. After Refresh in Excel, "Autofit column widths on update" (on unless you pass `autofit=False`) refits the pivot's columns by Excel's own rules, which can also narrow them. With `autofit=False`, xlpivot turns that Excel setting off so your widths stay.
- `filter_values` and `hide_items` keep the records whose value is shown, so every total counts only those records. A selection that leaves no records is refused. Several chosen values are written as Excel's "Select Multiple Items": the unchosen items are marked hidden and the page cell shows "(Multiple Items)", even when one item is left. One chosen value shows that value. Choosing every item is the same as (All). Blank, true/false and date items can be chosen or hidden too. From text (the command line, a spec file or `xlpivot-mcp`) name them as the messages show them: `(blank)`, `TRUE`, `FALSE` in any case, and dates as `2026-01-31`.
- `check` and `refresh` read the chosen values and hidden items back from a file. When a chosen or hidden value is no longer in the data, `refresh` drops it and adds a note, as Excel does; when none of a choice is left, the field goes back to showing all items.
- Charts are pivot charts of one pivot: one row field, any number of value fields (a pie has one). Chart types are column, bar, line and pie. A chart shows the pivot's items, so a chart of a pivot with a filter hides the filtered items. Conditional formats and Excel's own chart styles are not written.
- Slicers reach pivots on one pivot cache, that is one source with one date grouping. Slicers of Excel's timeline kind are not written. Slicer selection is stored as hidden items of the pivots, which is how Excel stores it. Slicer buttons use Excel's default style, so their look follows the theme of the computer that opens the file.
- A dashboard has one source per KPI group and charts of one source can group dates by different levels (they share one cache with every level), but only one date field. Multi-source dashboards, drawn rounded shapes and a navigation pane are not written. A viewer that does not calculate pivots, such as LibreOffice, shows the slicers as a text note and may redraw grouped dates differently.
- A dashboard, or any file with slicers or charts, loses them when it is loaded and saved again with openpyxl, because openpyxl does not read slicers and rewrites charts. `xlpivot check` still says the pivots are current, since their numbers are. Rebuild the file from its spec, or use `xlpivot refresh`, which changes only the pivot parts and the tiles.
- A slicer on a grouped date lists the two items Excel adds around the range (`<` the first date and `>` the last date). They hold no data, and Excel for Mac shows them greyed and cannot be made to hide them (tried `showMissing`, `crossFilter` and leaving the items out of the slicer, which Excel repairs). Slice on a text column such as `Quarter` for a clean list.
- A pivot is not resized after it is written. Excel grows it when the source grows.
- The cache is written as Excel writes it, with the records included. The file does not refresh when it opens unless you pass `refresh_on_open=True`.

## Not yet tested

- Excel on an x64 Windows PC. The Windows check runs on Windows 11 on Arm, which runs the same Excel for Windows. The XML reference files come from Excel 16.110.2 on a Mac.
- CI runs the tests on Python 3.10, 3.11, 3.12 and 3.13, with openpyxl 3.1.0 and the newest 3.1.x, and the LibreOffice tests in their own job.
- Files with much more than 100,000 source rows. With 100,000 rows and two pivots on one source, adding a pivot takes about one to three seconds, saving about one to seven seconds, and `xlpivot.check` a few seconds to about 20 seconds, depending on the machine. A Mac was quicker than a 2-core Linux machine.
