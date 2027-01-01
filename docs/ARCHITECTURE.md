# How xlpivot works

xlpivot writes each pivot twice. One copy is the pivot definition that Excel reads. The other is the numbers, written into ordinary cells.

## The pieces

| File | Job |
|------|-----|
| `api.py` | `add` checks the request, reads the source, computes the pivot, writes the cells and queues the pivot parts. |
| `model.py` | The request as plain data, and the checks that need no workbook. |
| `source.py` | Reads the source range into Python values and refuses what the cache cannot hold. |
| `compute.py` | Calculates the pivot and lays out the cells the way Excel does. |
| `xml/cache.py` | Writes the cache definition and the cache records. |
| `xml/table.py` | Writes the pivot table definition. |
| `xml/package.py` | Gives openpyxl's writer the objects it needs, and writes the relationships. |
| `check.py` | Reads a saved file and compares stored numbers with a fresh calculation. |

## The parts written

A pivot in an `.xlsx` file is three parts and the wiring between them.

- `xl/pivotTables/pivotTableN.xml` is the pivot table definition. It holds the location, which field is on which axis, the order of the items, and the value fields.
- `xl/pivotCache/pivotCacheDefinitionN.xml` describes the source and every source field. A field on an axis lists its distinct values as shared items.
- `xl/pivotCache/pivotCacheRecordsN.xml` holds a copy of the source rows. A field with shared items stores a position into that list. Other fields store the value.

The wiring is:

- the pivot table part has a relationship to the cache definition
- the cache definition has a relationship to the records
- the worksheet has a relationship to the pivot table part
- `workbook.xml` lists each cache once in `<pivotCaches>`, with its id
- `[Content_Types].xml` has an entry for each of the three parts

The cache id in the pivot table must equal the id in `workbook.xml`. Excel uses numbers like 130 or 158 for its ids. xlpivot uses small numbers, one more than the largest id already in the workbook. Ids only need to be unique inside one workbook.

## How the cache is shared

The first `add` for a source creates a cache and keeps a copy of the source values. A later `add` for the same source, which means the same sheet and the same range or table, finds that cache and joins it. Excel does the same when you copy a pivot.

The cache writes shared items for every field that sits on an axis in any pivot that uses it. Each pivot lists items only for its own axis fields. That is the layout Excel writes in its own files.

If the source values changed between two `add` calls, the second call raises an error. Two pivots must not disagree about the data they share.

## How the parts reach the file

openpyxl writes the pivots in `worksheet._pivots` and no others. Its writer needs only a few things from each one: `cache`, `cacheId`, `path`, `rel_type`, `_id` and a `_write` method. xlpivot adds its own small objects to that list. When you call `wb.save`, openpyxl calls their `_write`, and they write xlpivot's XML.

openpyxl's own pivot classes are not used for writing. They have bugs with shared caches and records, which are described in the project notes. The cost of this route is that the list is private to openpyxl. A new openpyxl release could change it, so the tests run against each supported release.

When openpyxl loads a file that has pivots, it keeps them and writes them back. That is how a file made by xlpivot survives `load_workbook` and `save`.

## How the numbers match Excel

The cells are written so that Excel's own Refresh changes nothing. The rules, each checked against a pivot that Excel saved:

- Items on an axis are ordered with numbers first, then text without regard to case, then blank last. A blank item is labelled `(blank)`.
- Without a column field, row 3 holds `Row Labels` and the value captions, then one row per item, then `Grand Total`.
- With a column field, row 3 holds the value caption and `Column Labels`, row 4 holds `Row Labels` and the column items, and the data starts in row 5.
- A value caption is `Sum of Revenue`, `Count of Revenue`, `Average of Revenue`, `Min of Revenue` or `Max of Revenue`.
- A filter field sits two rows above the pivot, with its name and `(All)`. With several filter fields, they sit one to a row above a blank row, in the order given, so a pivot with n filters starts at row n + 2 or lower. A chosen value shows in place of `(All)`, and several show `(Multiple Items)`.
- Two row fields show each outer item on its own row with its subtotal, then the inner items below it. Turning subtotals off leaves the outer row empty.
- Two column fields use three header rows: the value caption and `Column Labels`, the outer items with `Q1 Total` style columns, then the inner items.
- A column field with two value fields also uses three header rows, and ends with one `Total <caption>` column per value.
- A cell with no records behind it is empty. A group of blank values sums to 0.
- A grand total is calculated from all the records, not from the other totals. That is why an average total is not an average of averages.
- The bottom row is `rowGrandTotals` in the XML and the right-hand column is `colGrandTotals`.

xlpivot refuses a case it cannot match.

The XML itself follows what Excel writes, including the version numbers, the extension elements and the attribute set. The tests compare xlpivot's output with files saved by Excel.

## How `check` works

`check` opens the zip, finds every pivot table part, and reads its cache definition. It rebuilds the request from the XML (the fields, the aggregations, the totals and the captions), loads the source with openpyxl, runs the same `compute` that `add` uses, and compares the result with the cells.

It reads the source with saved results, not formulas. If a formula has no saved result, the pivot is reported as not checked.

## How it is tested

- Unit tests for the model, the aggregations, the XML writers and every error.
- Golden tests: the XML for eight layouts equals what Excel saved for the same pivot.
- Structure tests: the zip, the relationships, the content types, and the ECMA-376 schema.
- Round trip: openpyxl load and save, and pandas `read_excel`.
- A randomized comparison with pandas' own pivot calculation.
- LibreOffice opens the file and rebuilds the pivots. Its numbers must equal xlpivot's.
- A pack of files that a person opens in real Excel, with a checklist. This is done by hand before each release.
