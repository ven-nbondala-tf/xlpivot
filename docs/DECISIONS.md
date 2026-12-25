# Design notes

Design decisions behind xlpivot 0.2, each with its reason.

1. References for new options are produced in Excel for Mac by reconfiguring an existing Excel-made pivot with AppleScript (field orientation, layout form, repeat labels, number format, captions), then saving in place. Excel for Mac cannot create a new pivot cache from AppleScript, and VBA cannot be imported, so every reference starts from an Excel-made pivot over the same source.

2. Number formats are given per value as an optional last element: `("Revenue", "sum", "currency")` or `{"Revenue": ("sum", "currency")}`. A dict with `number_format` is also accepted. The three-element tuple replaces the 0.1 error for tuples of that length, nothing valid in 0.1 changes. Reason: it is the shortest form that keeps the 0.1 shapes working.
3. `currency_symbol` is one argument on `add`, applied to every value using "currency". Reason: one symbol per pivot is the common case; a literal format string covers the rest.
4. Decimal is converted to float where the source is read, so row, column and filter items and values all follow the same rule. Whole numbers below 1e15 become int so item labels match what Excel shows.
5. `sort` ("descending") is deferred to a later release. Excel's AppleScript exposes the automatic sort order as read-only, so a descending reference cannot be built or checked in Excel here, and 0.2.0 only ships what was checked in Excel or LibreOffice. It stays on the roadmap.
6. References made by reconfiguring an Excel pivot keep the cache items of fields that were on an axis earlier. Golden tests for those options (20 and up) therefore compare the pivot definition only, ignoring items of fields not on an axis and `createdVersion`. The cache parts are covered by the from-scratch goldens (01 to 14).
7. Outline, tabular and classic layouts use Excel's own refresh as the reference. Excel for Mac cannot switch an existing pivot to those layouts from AppleScript (`layout form` cannot be set, and `layout row default` only affects fields added later). Files were written with the layout flags, Excel refreshed them, and every cell was required every cell to be unchanged. 18 of those refreshed grids are stored in `tests/golden/layouts` and compared in the test suite. LIMITS.md says these layouts were checked by round trip only, not against Excel-written XML.
8. In outline and tabular, the first header cell reads "Row Labels", because that is what Excel writes when it refreshes such a file. The other label columns are headed by their field names.
9. Combinations that are not listed in LIMITS.md raise `UnsupportedPivotFeature`: no row field with several values, `values_on_rows` beyond one row field and several values, classic with no row field, classic with several values and no column field. Reason: no Excel reference exists, or Excel's refresh differed from what xlpivot writes.
10. The filter limit stays at two fields. Reason: no Excel-made reference exists for three filters, and the two-filter references cover the combinations with every layout.
11. `subtotals` for the last row field and the last column field is accepted and has no effect, since there is nothing to subtotal.
12. `subtotal_function` accepts only `"default"`. The other functions raise `UnsupportedPivotFeature`. Reason: they cannot be set through Excel's AppleScript, so they could not be checked.
13. True/false values in the source stay unsupported. Reason: no Excel-made reference exists for them.
14. `subtotal_position="top"` with the tabular layout raises `UnsupportedPivotFeature`, because Excel always shows tabular subtotals at the bottom. The default for tabular is "bottom".
15. A tuple with three elements in `values` is now `(field, aggregation, number format)`. It was an error in 0.1, so no valid 0.1 call changes meaning.
16. The row tree is built in one pass, because rescanning the leaf keys for every item grows quadratically with the number of items. Text labels that start with "=" are written as text, so a label can never become a formula. The second rule also applies to 0.1 files.
