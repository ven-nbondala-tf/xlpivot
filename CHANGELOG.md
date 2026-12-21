# Changelog

## Unreleased

- Add `xlpivot.add` for one row field, an optional column field, one or more value fields and an optional filter field.
- Sources: a worksheet's used range, an explicit range, or an Excel table.
- Pivots on one source share one cache.
- Write the cell values as well as the pivot definition, laid out as Excel lays them out.
- Add `xlpivot.check` to compare stored values with the source.
- Raise `UnsupportedPivotFeature` for everything else. See `docs/LIMITS.md`.
