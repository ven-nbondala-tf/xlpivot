# Decisions for 0.2.0

Decisions made while building 0.2.0, with the reason for each.

1. References for new options are produced in Excel for Mac by reconfiguring an existing Excel-made pivot with AppleScript (field orientation, layout form, repeat labels, number format, captions), then saving in place. Excel for Mac cannot create a new pivot cache from AppleScript, and VBA cannot be imported, so every reference starts from an Excel-made pivot over the same source.

2. Number formats are given per value as an optional last element: `("Revenue", "sum", "currency")` or `{"Revenue": ("sum", "currency")}`. A dict with `number_format` is also accepted. The three-element tuple replaces the 0.1 error for tuples of that length, nothing valid in 0.1 changes. Reason: the shortest form that keeps the 0.1 shapes working.
3. `currency_symbol` is one argument on `add`, applied to every value using "currency". Reason: one symbol per pivot is the common case; a literal format string covers the rest.
4. Decimal is converted to float where the source is read, so row, column and filter items and values all follow the same rule. Whole numbers below 1e15 become int so item labels match what Excel shows.
5. `sort` ("descending") is deferred to a later release. Excel's AppleScript exposes the automatic sort order as read-only, so a descending reference cannot be built or checked in Excel here, and 0.2.0 only ships what was checked in Excel or LibreOffice. It stays on the roadmap.
6. References made by reconfiguring an Excel pivot keep the cache items of fields that were on an axis earlier. Golden tests for those options (20 and up) therefore compare the pivot definition only, ignoring items of fields not on an axis and `createdVersion`. The cache parts are covered by the from-scratch goldens (01 to 14).
