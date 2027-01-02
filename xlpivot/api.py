"""The public functions: ``add`` puts a pivot into a workbook, ``save`` writes the file."""

from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import tempfile
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from dataclasses import field as dc_field
from typing import Any

from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment
from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from xlpivot import widths as fit
from xlpivot.compute import DIV_ZERO, Layout, compute
from xlpivot.errors import PivotValidationError
from xlpivot.grouping import apply_group
from xlpivot.model import DEFAULT_STYLE, PivotSpec, build_spec, check_flag
from xlpivot.source import Source, read_source
from xlpivot.xml.package import CachePart, TablePart

MAX_ROW = 1_048_576
CONTENTS_PROPERTY = "xlpivot-contents"
MAX_COLUMN = 16_384


@dataclass(frozen=True)
class PivotInfo:
    """What ``add`` returns: where the pivot went, and where its parts are.

    Every range is text such as ``"B5:F20"`` on ``sheet``, or None when the pivot has no such
    part. They let a chart, a formula or a dashboard point at the pivot without counting rows.

    - ``location``: the pivot itself, without its filter cells.
    - ``filter_range``: the filter cells above the pivot (the name and the chosen item).
    - ``row_labels``: the label cells of the rows, without the grand total row.
    - ``values``: the value cells, without the grand total row and column.
    - ``grand_total_row``: the value cells of the grand total row (or rows), without the corner.
    - ``grand_total_column``: the value cells of the grand total column, without the corner.
    - ``grand_total``: the cells where both totals meet.
    - ``value_fields``: for each value field, by its caption (such as ``"Sum of Revenue"``),
      the ranges of its data cells. One range per column of the pivot that shows the field.
    - ``row_fields``, ``column_fields``: how many fields are on each axis (a grouped date counts
      once for each level). ``values_on_rows``: the value captions are rows, not columns.
    """

    name: str
    sheet: str
    location: str
    filter_range: str | None = None
    row_labels: str | None = None
    values: str | None = None
    grand_total_row: str | None = None
    grand_total_column: str | None = None
    grand_total: str | None = None
    value_fields: dict[str, tuple[str, ...]] = dc_field(default_factory=dict)
    row_fields: int = 0
    column_fields: int = 0
    values_on_rows: bool = False


def _range(cells: Iterable[tuple[int, int]]) -> str | None:
    """The smallest range of (row, column) cells, or None for no cells."""
    pairs = list(cells)
    if not pairs:
        return None
    r0, r1 = min(r for r, _ in pairs), max(r for r, _ in pairs)
    c0, c1 = min(c for _, c in pairs), max(c for _, c in pairs)
    first, last = f"{get_column_letter(c0)}{r0}", f"{get_column_letter(c1)}{r1}"
    return first if first == last else f"{first}:{last}"


def _columns_of(cells: Iterable[tuple[int, int]]) -> list[str]:
    """Each column of the cells as vertical ranges, one per run of consecutive rows."""
    by_col: dict[int, list[int]] = {}
    for r, c in cells:
        by_col.setdefault(c, []).append(r)
    out: list[str] = []
    for c in sorted(by_col):
        run: list[int] = []
        for r in sorted(by_col[c]):
            if run and r != run[-1] + 1:
                out.append(_range((x, c) for x in run) or "")
                run = []
            run.append(r)
        out.append(_range((x, c) for x in run) or "")
    return out


def _parts(spec: PivotSpec, laid: Layout, top: int, row0: int, col0: int) -> dict[str, Any]:
    """The ranges of a finished pivot, from the layout that was written."""
    n_lab = laid.n_label_cols
    grand_rows = {i + laid.first_data_row for i, e in enumerate(laid.rows) if e.kind == "grand"}
    grand_cols = {n_lab + j for j, c in enumerate(laid.cols) if c[2] == "grand"}
    body_rows = [
        i + laid.first_data_row
        for i in range(len(laid.rows))
        if i + laid.first_data_row not in grand_rows
    ]

    def at(i: int, j: int) -> tuple[int, int]:
        return row0 + i, col0 + j

    cells = laid.value_cells
    plain = [(i, j) for (i, j) in cells if i not in grand_rows and j not in grand_cols]
    plain_set = set(plain)
    fields: dict[str, tuple[str, ...]] = {}
    for k in range(len(spec.values)):
        mine = [at(i, j) for (i, j), kk in cells.items() if kk == k and (i, j) in plain_set]
        if mine:
            fields[spec.caption(k)] = tuple(_columns_of(mine))
    page_width = max((len(line) for line in laid.page), default=0)
    return {
        "filter_range": _range(
            (top + i, col0 + j) for i in range(len(laid.page)) for j in range(max(page_width, 2))
        ),
        "row_labels": _range(at(i, j) for i in body_rows for j in range(n_lab)),
        "values": _range(at(i, j) for i, j in plain),
        "grand_total_row": _range(
            at(i, j) for (i, j) in cells if i in grand_rows and j not in grand_cols
        ),
        "grand_total_column": _range(
            at(i, j) for (i, j) in cells if j in grand_cols and i not in grand_rows
        ),
        "grand_total": _range(at(i, j) for (i, j) in cells if i in grand_rows and j in grand_cols),
        "value_fields": fields,
        "row_fields": len(spec.rows),
        "column_fields": len(spec.columns),
        "values_on_rows": spec.values_on_rows,
    }


def _resolve_target(target: Any, source: Any) -> tuple[Worksheet, int, int, bool]:
    if isinstance(target, Cell):
        ws = target.parent
        if not isinstance(ws, Worksheet):
            raise PivotValidationError("The target cell must belong to a normal worksheet.")
        return ws, target.row, target.column, False
    if isinstance(target, str) and "!" in target:
        if isinstance(source, Worksheet):
            src_sheet = source
        elif isinstance(source, tuple) and source and isinstance(source[0], Worksheet):
            src_sheet = source[0]
        else:
            raise PivotValidationError(
                "Pass the target as a cell, for example wb['Summary']['A3'], after creating the "
                "sheet with wb.create_sheet('Summary'). A text target such as 'Summary!A3' works "
                "when the source is a worksheet."
            )
        wb = src_sheet.parent
        sheet, ref = target.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'") if sheet.startswith("'") else sheet
        clean = ref.replace("$", "")
        if not re.fullmatch(r"[A-Za-z]{1,3}\d+", clean):
            raise PivotValidationError(f"{ref!r} is not a single cell such as 'A3'.")
        letters = clean.rstrip("0123456789").upper()
        row_no = int(clean[len(letters) :])
        col_no = column_index_from_string(letters)
        if not 1 <= row_no <= MAX_ROW or col_no > MAX_COLUMN:
            raise PivotValidationError(f"{ref!r} is outside the sheet. Choose a cell such as 'A3'.")
        created = sheet not in wb.sheetnames
        if sheet not in wb.sheetnames:
            # A text target names a sheet that does not exist yet: add it after the source sheet.
            try:
                wb.create_sheet(sheet, wb.index(src_sheet) + 1)
            except ValueError as exc:
                raise PivotValidationError(f"Cannot create the sheet {sheet!r}: {exc}") from None
        return wb[sheet], row_no, col_no, created
    raise PivotValidationError(
        "The target must be a cell, for example wb['Summary']['A3'] (create the sheet first with "
        "wb.create_sheet('Summary')), or text such as 'Summary!A3', which creates the sheet "
        "when it is missing."
    )


def _numfmt_id(wb: Workbook, fmt: str) -> int:
    """The id the saved workbook gives to a number format, as pivot caches refer to it."""
    builtin = BUILTIN_FORMATS_REVERSE.get(fmt)
    if builtin is not None:
        return int(builtin)
    return 164 + int(wb._number_formats.add(fmt))


def _workbook_pivots(wb: Workbook) -> list[Any]:
    return [p for ws in wb.worksheets for p in ws._pivots]


def _group_signature(group: Any) -> tuple[str, tuple[str, ...]] | None:
    """What makes two date groupings the same cache: the field and the levels."""
    return None if group is None else (group.field, tuple(group.levels))


def _date_format(spec: Any, snapshot: Any, value: dt.datetime) -> str:
    """The number format of the date column that holds ``value`` on the pivot's axes."""
    for name in (*spec.rows, *spec.columns, *spec.filters):
        i = snapshot.index(name)
        if "d" in snapshot.kinds[i] and value in snapshot.columns[i]:
            return str(snapshot.formats[i])
    return "General"


def _existing_box(p: Any) -> tuple[int, int, int, int]:
    box = getattr(p, "box", None)
    if box is not None:
        return box  # type: ignore[no-any-return]
    c0, r0, c1, r1 = range_boundaries(p.location.ref)
    return r0, c0, r1, c1


def add(
    source: Any,
    *,
    target: Any,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Mapping[str, Any] | Sequence[tuple[Any, ...]],
    filters: Sequence[str] = (),
    name: str,
    grand_total_row: bool = True,
    grand_total_column: bool = True,
    subtotals: bool | Mapping[str, bool] = True,
    values_on_rows: bool = False,
    layout: str = "compact",
    classic: bool = False,
    repeat_item_labels: bool = False,
    subtotal_position: str | None = None,
    subtotal_function: str = "default",
    style: str = DEFAULT_STYLE,
    currency_symbol: str = "$",
    row_header_caption: str | None = None,
    column_header_caption: str | None = None,
    refresh_on_open: bool = False,
    sort: Mapping[str, str] | None = None,
    sort_by_value: Mapping[str, str] | None = None,
    show_values_as: Mapping[Any, str] | None = None,
    group_dates: Mapping[str, Sequence[str]] | None = None,
    autofit: bool = True,
    filter_values: Mapping[str, Any] | None = None,
    hide_items: Mapping[str, Any] | None = None,
    group_unused: bool = False,
) -> PivotInfo:
    """Add a native Excel pivot table to a workbook.

    The request is checked before anything is written. If it is refused, the workbook is left as
    it was. The pivot's cells are filled with the values Excel shows, so the file reads the same
    before and after Excel refreshes it.

    Parameters
    ----------
    source : Worksheet, (Worksheet, str), str
        The source data, with one header row. A worksheet uses its used range. A
        ``(worksheet, "A1:F13")`` pair or the text ``"Data!A1:F13"`` names a range. The name of an
        Excel table uses that table. Header names must be text and unique, ignoring case.
    target : Cell or str
        The top-left cell of the pivot, such as ``wb["Summary"]["A3"]``. Text such as
        ``"Summary!A3"`` also works when ``source`` is a worksheet or a ``(worksheet, range)``
        pair. If that sheet does not exist, it is created after the source sheet. With a Cell,
        create the sheet first with ``wb.create_sheet("Summary")``. Leave one row above the pivot
        for each filter field, plus one empty row.
    rows : sequence of str
        Row fields, outermost first. At most six. Empty only with one column field and one
        value field.
    columns : sequence of str, default ()
        Column fields, outermost first. At most two.
    values : dict or sequence
        The value fields, at most ten. A dict maps a field to an aggregation
        (``{"Revenue": "sum"}``), or to ``(aggregation, format)``. A list of
        ``(field, aggregation)`` or ``(field, aggregation, format)`` tuples lets one field appear
        twice. Aggregations are ``"sum"``, ``"count"``, ``"average"``, ``"min"`` and ``"max"``.
        A format is ``"currency"``, ``"number"``, ``"number2"``, ``"percent"``, an Excel format
        string, or a dict ``{"number_format": "0.000"}``.
    filters : sequence of str, default ()
        Filter (page) fields, shown above the pivot with "(All)" selected, or with the items you
        choose in ``filter_values``. Any number: Excel stacks them one to a row.
    name : str
        The pivot table's name. Text without control characters. It must be unique in the
        workbook.
    grand_total_row : bool, default True
        Show the grand total row at the bottom.
    grand_total_column : bool, default True
        Show the grand total column at the right.
    subtotals : bool or dict, default True
        ``False`` turns the subtotals off for every row and column field. A dict such as
        ``{"Quarter": False}`` turns them off per field. The innermost field has no subtotal.
    values_on_rows : bool, default False
        Put the value names on the rows instead of the columns. Needs a row field and at least two
        value fields. In the outline, tabular and classic layouts it needs exactly two value
        fields, at most one column field and no filter, sorting or ``show_values_as``.
    layout : str, default "compact"
        ``"compact"``, ``"outline"`` or ``"tabular"``, in any case.
    classic : bool, default False
        Use Excel's classic layout (drop zones in the grid). It implies the tabular layout.
    repeat_item_labels : bool, default False
        Repeat every item label on each row. Needs the outline or tabular layout.
    subtotal_position : str or None, default None
        ``"top"`` or ``"bottom"``. ``None`` means top, and bottom for the tabular layout, which
        cannot put subtotals at the top.
    subtotal_function : str, default "default"
        Only ``"default"`` is accepted: subtotals follow the value's own aggregation.
    style : str, default "PivotStyleLight16"
        A built-in style name such as ``"PivotStyleMedium9"`` (Light, Medium or Dark, 1 to 28).
    currency_symbol : str, default "$"
        The symbol the ``"currency"`` format uses.
    row_header_caption : str or None, default None
        The heading of the row column, instead of "Row Labels". Compact layout only.
    column_header_caption : str or None, default None
        The heading of the column area, instead of "Column Labels". Compact layout only.
    refresh_on_open : bool, default False
        Ask Excel to refresh the pivot when the file opens. Without it, Excel shows the stored
        values until someone refreshes.
    autofit : bool, default True
        Widen the columns of the pivot so every value and label fits. Only widens: a column that
        is already wider keeps its width. Excel itself refits the columns when the pivot is
        refreshed. Pass ``False`` to leave the column widths alone.
    filter_values : dict or None, default None
        Choose the shown items of filter fields: ``{"Entity": "US"}`` for one value, or
        ``{"Entity": ["US", "UK"]}`` for several (Excel's "Select Multiple Items"). The totals
        count only the chosen items. An unknown value is refused and the items found are listed.
    hide_items : dict or None, default None
        Hide items of row or column fields: ``{"Account": [7400]}``. The totals count only the
        items that stay. Hiding every item of a field is refused.
    sort : dict or None, default None
        Sort a row or column field by name: ``{"Region": "descending"}``. Values are
        ``"ascending"`` or ``"descending"``.
    sort_by_value : dict or None, default None
        Sort the one row field by its totals: ``{"Region": "descending"}``. Needs one row field,
        no column field and one value field.
    show_values_as : dict or None, default None
        Show a value as a share of a total: ``{"Revenue": "percent_of_total"}``. The options are
        ``"percent_of_total"``, ``"percent_of_column"`` and ``"percent_of_row"``. Name a field
        used twice as the pair ``("Revenue", "sum")``.
    group_dates : dict or None, default None
        Group one date field by ``"years"``, ``"quarters"`` and ``"months"``:
        ``{"Date": ["years", "months"]}``. Compact layout, date as a row or column field, whole
        days with no blanks.
    group_unused : bool, default False
        Let ``group_dates`` name a date field that is not a row or column field of this pivot.
        The grouping is then kept in the pivot cache only. Use it so that pivots on one source
        share one cache, and one slicer, with a pivot that does use the grouped date.

    Returns
    -------
    PivotInfo
        ``name``, ``sheet`` and ``location`` (such as ``"A3:C12"``) of the new pivot.

    Raises
    ------
    PivotValidationError
        The request is wrong: an unknown field, a bad option value, a target that overlaps the
        source or does not fit on the sheet.
    UnsupportedPivotFeature
        The request is valid Excel but xlpivot does not write it yet, such as an eleventh value
        field or the Product aggregation.

    Examples
    --------
    >>> xlpivot.add(
    ...     wb["Data"],
    ...     target=wb["Summary"]["A3"],
    ...     rows=["Region"],
    ...     columns=["Quarter"],
    ...     values={"Revenue": "sum"},
    ...     name="RevenueByRegion",
    ... )  # doctest: +SKIP
    PivotInfo(name='RevenueByRegion', sheet='Summary', location='A3:D8')
    """
    refresh_on_open = check_flag("refresh_on_open", refresh_on_open)
    autofit = check_flag("autofit", autofit)
    spec = build_spec(
        name=name,
        rows=rows,
        columns=columns,
        values=values,
        filters=filters,
        grand_total_row=grand_total_row,
        grand_total_column=grand_total_column,
        subtotals=subtotals,
        values_on_rows=values_on_rows,
        layout=layout,
        classic=classic,
        repeat_item_labels=repeat_item_labels,
        subtotal_position=subtotal_position,
        subtotal_function=subtotal_function,
        style=style,
        currency_symbol=currency_symbol,
        row_header_caption=row_header_caption,
        column_header_caption=column_header_caption,
        sort=sort,
        sort_by_value=sort_by_value,
        show_values_as=show_values_as,
        group_dates=group_dates,
        group_unused=group_unused,
        filter_values=filter_values,
        hide_items=hide_items,
    )
    ws, row0, col0, created = _resolve_target(target, source)
    wb = ws.parent
    try:
        return _add_pivot(ws, row0, col0, source, spec, refresh_on_open, autofit)
    except BaseException:
        if created:  # a refused request leaves the workbook as it was
            wb.remove(ws)
        raise


def _add_pivot(
    ws: Worksheet,
    row0: int,
    col0: int,
    source: Any,
    spec: PivotSpec,
    refresh_on_open: bool,
    autofit: bool = True,
) -> PivotInfo:
    wb = ws.parent
    source_sheet = source[0] if isinstance(source, tuple) and source else source
    if isinstance(source_sheet, Worksheet) and source_sheet.parent is not wb:
        raise PivotValidationError("The target must be in the same workbook as the source.")
    snapshot = read_source(source, wb)
    if spec.group is not None:
        apply_group(snapshot, spec.group[0], spec.group[1])
    for field in spec.fields():
        snapshot.index(field)
    laid = compute(spec, snapshot, row0)

    top = row0 - (len(laid.page) + 1 if laid.page else 0)
    bottom = row0 + laid.height - 1
    right = col0 + laid.width - 1
    if bottom > MAX_ROW or right > MAX_COLUMN:
        raise PivotValidationError("The pivot does not fit on the sheet at this target.")
    if snapshot.covers(ws.title, col0, top, right, bottom):
        raise PivotValidationError(
            "The pivot would overlap its source data. Choose a target outside the source range, "
            "for example on another sheet."
        )
    for table in ws.tables.values():
        t0, t1, t2, t3 = range_boundaries(table.ref)
        if not (right < t0 or col0 > t2 or bottom < t1 or top > t3):
            raise PivotValidationError(
                f"The pivot would overlap the Excel table {table.displayName!r}. "
                "Excel does not allow that, so choose a target outside the table."
            )
    for merged in ws.merged_cells.ranges:
        if not (
            right < merged.min_col
            or col0 > merged.max_col
            or bottom < merged.min_row
            or top > merged.max_row
        ):
            raise PivotValidationError(
                f"The pivot would overlap the merged cells {merged.coord}. "
                "Unmerge them or choose another target."
            )
    pivots = _workbook_pivots(wb)
    if any(p.name.casefold() == spec.name.casefold() for p in pivots):
        raise PivotValidationError(f"The workbook already has a pivot named {spec.name!r}.")
    for p in ws._pivots:
        r0, c0, r1, c1 = _existing_box(p)
        if not (right < c0 or col0 > c1 or bottom < r0 or top > r1):
            raise PivotValidationError(f"The pivot would overlap the pivot {p.name!r}.")
    for r in range(top, bottom + 1):
        for c in range(col0, right + 1):
            held = ws._cells.get((r, c))
            if held is not None and held.value is not None:
                raise PivotValidationError(
                    f"Cell {get_column_letter(c)}{r} on {ws.title!r} already holds a value. "
                    "Choose an empty area for the pivot."
                )

    snapshot.numfmt_ids = [_numfmt_id(wb, fmt) for fmt in snapshot.formats]
    # Pivots on one source with the same date grouping share one pivot cache. A different grouping
    # is a cache of its own over the same range, as Excel allows: the group is part of the cache.
    caches: dict[tuple[Any, ...], CachePart] = wb.__dict__.setdefault("_xlpivot_caches", {})
    cache_key = (*snapshot.key, _group_signature(snapshot.group))
    cache = caches.get(cache_key)
    if cache is not None:
        old = cache.source
        if old.headers != snapshot.headers or old.columns != snapshot.columns:
            raise PivotValidationError(
                "The source data changed between two xlpivot.add calls, so the pivots would "
                "disagree. Add all pivots for one source before you change it."
            )
    else:
        used = [getattr(p, "cacheId", 0) or 0 for p in pivots]
        cache = CachePart(snapshot, max([0, *used]) + 1, refresh_on_open)
        caches[cache_key] = cache
    if refresh_on_open:
        cache.refresh_on_open = True
    for field in (*spec.rows, *spec.columns, *spec.filters):
        level_of = snapshot.group_level(field)
        cache.axis_fields.setdefault(snapshot.group.field if level_of else field, None)

    _write_cells(ws, spec, snapshot, laid, (top, row0, col0))

    format_ids = tuple(None if f is None else _numfmt_id(wb, f) for f in spec.formats)
    for (i, j), k in laid.value_cells.items():
        fmt = spec.formats[k]
        if fmt is not None:
            ws.cell(row0 + i, col0 + j).number_format = fmt

    if autofit:
        fit.widen(ws, fit.fit_pivot(ws, spec, laid, (top, row0, col0)))

    ref = f"{get_column_letter(col0)}{row0}:{get_column_letter(right)}{bottom}"
    ws.add_pivot(TablePart(spec, laid, cache, ref, (top, col0, bottom, right), format_ids, autofit))
    return PivotInfo(
        name=spec.name, sheet=ws.title, location=ref, **_parts(spec, laid, top, row0, col0)
    )


def _write_cells(
    ws: Worksheet,
    spec: PivotSpec,
    snapshot: Source,
    laid: Layout,
    origin: tuple[int, int, int],
) -> None:
    """Write the grid and the page filter cells.

    This is a function of its own so that the loops over every cell sit in a small code object.
    On Python 3.12, line tracing (coverage) costs more per line inside a function with a long
    docstring, and the loop runs once per cell.
    """
    top, row0, col0 = origin
    for i, line in enumerate(laid.grid):
        for j, value in enumerate(line):
            if value is not None:
                written = ws.cell(row0 + i, col0 + j)
                written.value = value
                if value == DIV_ZERO and (i, j) in laid.value_cells:
                    written.data_type = "e"  # an error value, as Excel writes it
                elif isinstance(value, str):
                    written.data_type = "s"  # text that starts with "=" must stay text
                if isinstance(value, dt.datetime):
                    written.number_format = _date_format(spec, snapshot, value)
                    if j < laid.n_label_cols:  # a row label: left aligned, indented as Excel does
                        entry = i - laid.first_data_row
                        depth = 0
                        if spec.layout == "compact" and 0 <= entry < len(laid.rows):
                            depth = max(len(laid.rows[entry].key) - 1, 0)
                        written.alignment = Alignment(horizontal="left", indent=depth)
    for i, line in enumerate(laid.page):
        for j, value in enumerate(line):
            page_cell = ws.cell(top + i, col0 + j)
            page_cell.value = value
            if isinstance(value, dt.datetime):
                page_cell.number_format = _date_format(spec, snapshot, value)
            if isinstance(value, str):
                page_cell.data_type = "s"


def _remember_contents(workbook: Workbook) -> None:
    """Note how many charts and slicers the file has, so that ``check`` can tell when they are lost.

    Loading and saving with openpyxl drops slicers and rewrites charts. The count travels in a
    custom document property, which openpyxl keeps.
    """
    from openpyxl.packaging.custom import StringProperty

    charts = sum(len(ws._charts) for ws in workbook.worksheets)
    slicers = len(workbook.__dict__.get("_xlpivot_slicers") or [])
    props = workbook.custom_doc_props
    props.props = [p for p in props.props if p.name != CONTENTS_PROPERTY]
    if charts or slicers:
        props.append(
            StringProperty(name=CONTENTS_PROPERTY, value=f"charts={charts};slicers={slicers}")
        )


def save_to(workbook: Workbook, path: str | os.PathLike[str]) -> None:
    """Save through a temporary local file, then copy it to ``path``.

    An .xlsx file is a zip archive and openpyxl writes it with random access. Some
    destinations, such as a Unity Catalog volume under ``/Volumes``, accept only sequential
    writes, so saving to them directly fails with ``OSError: [Errno 5]``.
    """
    fd, tmp = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        _remember_contents(workbook)
        workbook.save(tmp)
        specs = workbook.__dict__.get("_xlpivot_slicers")
        if specs:
            from xlpivot.slicers import write_slicers

            write_slicers(tmp, specs)
        kpis = workbook.__dict__.get("_xlpivot_kpis")
        if kpis:
            from xlpivot.dashboard import write_cached_values

            write_cached_values(tmp, kpis)
        if any(ws._charts for ws in workbook.worksheets):
            from xlpivot.charts import name_workbook

            name_workbook(tmp, os.path.basename(os.fspath(path)))
        shutil.copyfile(tmp, path)
    finally:
        os.unlink(tmp)


def save(workbook: Workbook, path: str | os.PathLike[str]) -> None:
    """Save the workbook, with its pivots, to ``path``.

    The file is written to a temporary local file first and then copied, so ``path`` can be a
    Unity Catalog volume (``/Volumes/...``) or another location that cannot seek. Saving an
    .xlsx directly to a volume fails with ``OSError: [Errno 5]``.

    Parameters
    ----------
    workbook : openpyxl.Workbook
        The workbook that ``add`` wrote pivots to.
    path : str or os.PathLike
        The file to write, such as ``"report.xlsx"`` or
        ``"/Volumes/<catalog>/<schema>/<volume>/report.xlsx"``. An existing file is replaced.

    Returns
    -------
    None

    Raises
    ------
    PivotValidationError
        ``workbook`` is not an openpyxl ``Workbook``.
    OSError
        The destination cannot be written.

    Examples
    --------
    >>> xlpivot.save(wb, "report.xlsx")  # doctest: +SKIP
    """
    if not isinstance(workbook, Workbook):
        raise PivotValidationError(
            f"save needs an openpyxl Workbook as its first argument. Found {workbook!r}."
        )
    save_to(workbook, path)
