# Changelog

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
