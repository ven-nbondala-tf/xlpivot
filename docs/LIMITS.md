# Limits of xlpivot 0.1

xlpivot writes a pivot only when it is sure the pivot is correct. Anything else raises
`UnsupportedPivotFeature`, and the error names the feature.

## What is supported

- Source: a worksheet's used range with a header row, an explicit range, or an Excel table by name.
- Fields: one row field, up to one column field, one or more value fields, and one filter field.
- Aggregations: sum, count, average, min and max.
- Grand totals: on by default, each one can be turned off.
- Layout: a name, a target cell and one built-in pivot style.
- Source values: text, numbers, dates and blanks. Dates must sit in a column that is not a row, column, filter or value field.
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

Second, files made by xlpivot were opened in Excel 16.110.2 on a Mac, and every pivot was refreshed. Excel changed no cell in any of 15 files, so the stored numbers equal what Excel calculates. These files also covered grand totals turned off (each one and both), a column field together with a filter field, average, count, min and max, a pivot style, `refresh_on_open`, a date column in the source, and four pivots on one source.

That second check is run by hand, not by the test suite.

## Not supported yet

These raise `UnsupportedPivotFeature`.

- More than one row field, and with it subtotals. The `subtotals` option is accepted and has no effect until then.
- More than one column field.
- A column field together with several value fields.
- More than one filter field.
- A field used both as a row, column or filter and as a value.
- Dates as a row, column or filter field, and dates as a value.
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

- The source is copied when you call `add`. Add every pivot for one source before you change the source.
- The pivot cells hold the numbers as they stand at that moment. Excel recalculates them when you refresh the pivot. A refresh also picks up later changes to the source.
- Item order follows a simple rule: numbers first, then text without regard to case, then blank last. Excel sorts with the language rules of your computer, so some accented text may sort differently after a refresh.
- `average`, `min` and `max` raise an error for a group that has no numbers. Excel shows an error or an empty cell there.
- A pivot is not resized after it is written. Excel grows it when the source grows.
- The cache is written as Excel writes it, with the records included. The file does not refresh when it opens unless you pass `refresh_on_open=True`.

## Not yet tested

- Excel on Windows. The reference files come from Excel 16.110.2 on a Mac. Windows Excel must be checked before version 1.0.
- Python 3.10 to 3.12. The tests have run on 3.13 only. The CI workflow covers 3.10 to 3.13 and runs after the first push.
- Files with more than about 100,000 source rows. 100,000 rows with three columns take under two seconds.
