# Limits of xlpivot 0.1

xlpivot writes a pivot only when it is sure the pivot is correct. Anything else raises
`UnsupportedPivotFeature`, and the error names the feature.

## What is supported

- Source: a worksheet's used range with a header row, an explicit range, or an Excel table by name.
- Fields: one or two row fields, up to two column fields, one or more value fields, and up to two filter fields. See the shapes below for the combinations.
- Aggregations: sum, count, average, min and max.
- Value fields accept built-in and custom Excel number formats. Use numeric formats, not dates or times: openpyxl would read those numbers back as dates or times. xlpivot does not validate the full Excel format syntax.
- Grand totals: on by default, each one can be turned off.
- Layout: a name, a target cell and one built-in pivot style.
- Source values: text, numbers, dates and blanks. A date column can be the only row field, when every value is a whole day with no blanks. Any other date column must not be a column, filter or value field.
- Subtotals: with two row fields, each outer item shows a subtotal, and `subtotals=False` turns them off.
- Several pivots in one workbook, including several on one source. Pivots on the same source share one cache.

## Checked against Excel

Every layout xlpivot writes has been checked in two ways.

First, the XML is compared with a pivot that Excel itself saved. This is part of the test suite. It covers:

- one row field with one value field
- one row field with one column field and one value field
- one row field with two value fields
- one row field with one filter field
- blank cells in a row field and in a value field
- numbers and text mixed in one row field
- an Excel table as the source
- two pivots on one source
- two row fields, with subtotals on and with subtotals off
- one row field with two column fields
- a date column as the row field
- two filter fields
- one column field with two value fields

Second, files made by xlpivot were opened in Excel 16.110.2 on a Mac, and every pivot was refreshed. Excel changed no cell in any of 15 files, so the stored numbers equal what Excel calculates. These files also covered grand totals turned off (each one and both), a column field together with a filter field, average, count, min and max, a pivot style, `refresh_on_open`, a date column in the source, and four pivots on one source.

That second check is run by hand, not by the test suite. It was repeated for the layouts with two row fields (subtotals on and off), two column fields, two filter fields, a date row field, and a column field with two value fields. Excel changed no cell in any of 11 more files.

## Not supported yet

These raise `UnsupportedPivotFeature`.

- More than two row fields, more than two column fields, more than two filter fields.
- Two row fields together with a column field or with several value fields.
- Two column fields together with several value fields, or with `subtotals=False`.
- A column field together with more than two value fields.
- A field used both as a row, column or filter and as a value.
- Dates as a column field, a filter field, a second row field or a value, and a date row field with blanks or times of day.
- Formulas in the source. Write the values first.
- True or false values, error values, times and durations in the source.
- Text longer than 255 characters in the source.
- Calculated fields and items.
- Grouping of dates or numbers.
- "Show values as" options.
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
- Dates in a row field show with the number format of the source column, left aligned, as Excel does. A date that openpyxl or pandas wrote has the format `yyyy-mm-dd h:mm:ss`, so the labels show a time of 00:00:00. Excel shows the same when you build the pivot by hand. Set the source column's number format (for example `yyyy-mm-dd`) before you call `add` if you want dates only.
- Text that differs only in case is one item, as in Excel. The pivot shows the spelling that appears first in the source.
- Item order follows a simple rule: numbers first, then text without regard to case, then blank last. Excel sorts with the language rules of your computer, so some accented text may sort differently after a refresh.
- A group with no values at all shows an empty cell for `sum` and `count`, as Excel does after a refresh. `average`, `min` and `max` raise an error for such a group, because their Excel display has not been checked.
- A pivot is not resized after it is written. Excel grows it when the source grows.
- The cache is written as Excel writes it, with the records included. The file does not refresh when it opens unless you pass `refresh_on_open=True`.

## Not yet tested

- Value field number formats after a manual refresh in Excel. The automated tests check the saved field definitions and the cell formats read back by openpyxl.
- Excel on Windows. The reference files come from Excel 16.110.2 on a Mac. Windows Excel must be checked before version 1.0.
- CI runs the tests on Python 3.10, 3.11, 3.12 and 3.13, with openpyxl 3.1.0 and the newest 3.1.x, and the LibreOffice tests in their own job.
- Files with much more than 100,000 source rows. With 100,000 rows and two pivots on one source, adding a pivot takes about one to three seconds, saving about one to seven seconds, and `xlpivot.check` a few seconds to about 20 seconds, depending on the machine. A Mac was quicker than a 2-core Linux machine.
