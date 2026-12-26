"""The public functions: ``add`` puts a pivot into a workbook, ``save`` writes the file."""

from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import tempfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment
from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from xlpivot.compute import DIV_ZERO, compute
from xlpivot.errors import PivotValidationError
from xlpivot.grouping import apply_group
from xlpivot.model import DEFAULT_STYLE, build_spec, check_flag
from xlpivot.source import read_source
from xlpivot.xml.package import CachePart, TablePart

MAX_ROW = 1_048_576
MAX_COLUMN = 16_384


@dataclass(frozen=True)
class PivotInfo:
    """What ``add`` returns: where the pivot went."""

    name: str
    sheet: str
    location: str


def _resolve_target(target: Any, source: Any) -> tuple[Worksheet, int, int]:
    if isinstance(target, Cell):
        ws = target.parent
        if not isinstance(ws, Worksheet):
            raise PivotValidationError("The target cell must belong to a normal worksheet.")
        return ws, target.row, target.column
    if isinstance(target, str) and "!" in target:
        if isinstance(source, Worksheet):
            wb = source.parent
        elif isinstance(source, tuple) and source and isinstance(source[0], Worksheet):
            wb = source[0].parent
        else:
            raise PivotValidationError(
                "Pass the target as a cell, for example wb['Summary']['A3']. "
                "A text target such as 'Summary!A3' works when the source is a worksheet."
            )
        sheet, ref = target.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'") if sheet.startswith("'") else sheet
        if sheet not in wb.sheetnames:
            raise PivotValidationError(f"The workbook has no sheet named {sheet!r}.")
        clean = ref.replace("$", "")
        if not re.fullmatch(r"[A-Za-z]{1,3}\d+", clean):
            raise PivotValidationError(f"{ref!r} is not a single cell such as 'A3'.")
        cell = wb[sheet][clean.upper()]
        return wb[sheet], cell.row, cell.column
    raise PivotValidationError("The target must be a cell, for example wb['Summary']['A3'].")


def _numfmt_id(wb: Workbook, fmt: str) -> int:
    """The id the saved workbook gives to a number format, as pivot caches refer to it."""
    builtin = BUILTIN_FORMATS_REVERSE.get(fmt)
    if builtin is not None:
        return int(builtin)
    return 164 + int(wb._number_formats.add(fmt))


def _workbook_pivots(wb: Workbook) -> list[Any]:
    return [p for ws in wb.worksheets for p in ws._pivots]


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
) -> PivotInfo:
    """Add a pivot table to a workbook.

    ``source`` is a worksheet (its used range), a ``(worksheet, "A1:F13")`` pair, a string like
    ``"Data!A1:F13"``, or the name of an Excel table. ``target`` is the top-left cell of the
    pivot. The request is checked before anything is written to the workbook.
    """
    refresh_on_open = check_flag("refresh_on_open", refresh_on_open)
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
    )
    ws, row0, col0 = _resolve_target(target, source)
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
    caches: dict[tuple[str, str], CachePart] = wb.__dict__.setdefault("_xlpivot_caches", {})
    cache = caches.get(snapshot.key)
    if cache is not None:
        old = cache.source
        if old.group != snapshot.group:
            raise PivotValidationError(
                "Pivots on one source share one pivot cache, so they must group the dates the "
                "same way. Give every pivot on this source the same group_dates, or none."
            )
        if old.headers != snapshot.headers or old.columns != snapshot.columns:
            raise PivotValidationError(
                "The source data changed between two xlpivot.add calls, so the pivots would "
                "disagree. Add all pivots for one source before you change it."
            )
    else:
        used = [getattr(p, "cacheId", 0) or 0 for p in pivots]
        cache = CachePart(snapshot, max([0, *used]) + 1, refresh_on_open)
        caches[snapshot.key] = cache
    if refresh_on_open:
        cache.refresh_on_open = True
    for field in (*spec.rows, *spec.columns, *spec.filters):
        level_of = snapshot.group_level(field)
        cache.axis_fields.setdefault(snapshot.group.field if level_of else field, None)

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
            if isinstance(value, str):
                page_cell.data_type = "s"

    format_ids = tuple(None if f is None else _numfmt_id(wb, f) for f in spec.formats)
    for (i, j), k in laid.value_cells.items():
        fmt = spec.formats[k]
        if fmt is not None:
            ws.cell(row0 + i, col0 + j).number_format = fmt

    ref = f"{get_column_letter(col0)}{row0}:{get_column_letter(right)}{bottom}"
    ws.add_pivot(TablePart(spec, laid, cache, ref, (top, col0, bottom, right), format_ids))
    return PivotInfo(name=spec.name, sheet=ws.title, location=ref)


def save_to(workbook: Workbook, path: str | os.PathLike[str]) -> None:
    """Save through a temporary local file, then copy it to ``path``.

    An .xlsx file is a zip archive and openpyxl writes it with random access. Some
    destinations, such as a Unity Catalog volume under ``/Volumes``, accept only sequential
    writes, so saving to them directly fails with ``OSError: [Errno 5]``.
    """
    fd, tmp = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        workbook.save(tmp)
        shutil.copyfile(tmp, path)
    finally:
        os.unlink(tmp)


def save(workbook: Workbook, path: str | os.PathLike[str]) -> None:
    """Save the workbook with its pivots to ``path``.

    The file is written to a temporary local file first and then copied, so ``path`` can be a
    Unity Catalog volume (``/Volumes/...``) or another location that cannot seek.
    """
    if not isinstance(workbook, Workbook):
        raise PivotValidationError(
            f"save needs an openpyxl Workbook as its first argument. Found {workbook!r}."
        )
    save_to(workbook, path)
