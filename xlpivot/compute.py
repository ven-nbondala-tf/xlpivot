"""Compute a pivot in pure Python, laid out the way Excel lays it out after a refresh.

The layouts here match pivots written by Excel itself: one or two row fields, up to two column
fields, one or several value fields, and up to two filter fields above the pivot.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any

from openpyxl.utils import get_column_letter

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature
from xlpivot.model import PivotSpec
from xlpivot.source import Source

BLANK_LABEL = "(blank)"


def sort_key(value: Any) -> tuple[Any, ...]:
    """Excel's item order: numbers, then text without regard to case, then blank last."""
    if value is None:
        return (2,)
    if isinstance(value, str):
        return (1, value.casefold(), value)
    return (0, value)


def distinct(column: list[Any]) -> list[Any]:
    """Distinct values in order of first appearance. This is the order of the cache items."""
    seen: dict[Any, None] = {}
    for v in column:
        seen.setdefault(v, None)
    return list(seen)


def label(value: Any) -> Any:
    """What Excel prints in a row or column heading."""
    return BLANK_LABEL if value is None else value


@dataclass
class Layout:
    """The finished pivot: where it sits, what its cells hold, and what the XML needs."""

    height: int
    width: int
    grid: list[list[Any]]  # pivot area, row by row, relative to the target cell
    row_groups: list[tuple[Any, list[Any]]]  # outer row item, then its inner items (two fields)
    col_groups: list[tuple[Any, list[Any]]]  # the same for columns (empty without a column field)
    first_header_row: int
    first_data_row: int
    page: list[list[Any]] = field(default_factory=list)  # cells above the pivot
    value_cells: dict[tuple[int, int], int] = field(default_factory=dict)  # (row, col) -> value k

    @property
    def row_page_count(self) -> int:
        return len(self.page)


def _number(value: float | int) -> float | int:
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def aggregate(how: str, values: list[Any], field_name: str) -> Any:
    """Aggregate the non-blank values of one group the way Excel does."""
    if how in ("count", "sum") and not values:
        return None  # Excel leaves the cell empty when a group has no values at all
    if how == "count":
        return len(values)
    if how == "sum":
        return _number(sum(values))
    if not values:
        raise UnsupportedPivotFeature(
            f"a group with no numbers for {how!r} of {field_name!r}",
            "Excel shows an error or an empty cell there, and xlpivot does not write that yet.",
        )
    if how == "average":
        return _number(sum(values) / len(values))
    return _number(min(values) if how == "min" else max(values))


def check_value_field(source: Source, field_name: str, how: str) -> None:
    """Refuse a value field the chosen aggregation cannot work on."""
    kinds = source.kinds[source.index(field_name)]
    if "d" in kinds:
        raise UnsupportedPivotFeature(f"a date field as a value ({field_name!r})")
    if how != "count" and "s" in kinds:
        raise PivotValidationError(
            f"{field_name!r} holds text, so {how!r} does not work on it. Use 'count' instead."
        )


def check_axis_field(source: Source, field_name: str, role: str, alone: bool) -> None:
    """Refuse axis fields whose Excel layout has not been checked against Excel.

    A date field is allowed as the only row field, when every value is a whole day.
    """
    kinds = source.kinds[source.index(field_name)]
    if "d" not in kinds:
        return
    column = source.columns[source.index(field_name)]
    plain = kinds == frozenset({"d"}) and all(v.time() == dt.time(0) for v in column)
    if role == "row" and alone and plain:
        return
    raise UnsupportedPivotFeature(
        f"a date field as a column, filter or second row field ({field_name!r})"
        if role != "row" or not alone
        else f"a date field with blanks or times as a row field ({field_name!r})",
        "Excel may group dates. Use the date as the only row field, or as a plain source column.",
    )


def _groups(columns: list[list[Any]]) -> list[tuple[Any, list[Any]]]:
    """Sorted outer items, each with the sorted inner items that occur with it."""
    outer = sorted(distinct(columns[0]), key=sort_key)
    if len(columns) == 1:
        return [(o, []) for o in outer]
    seen: dict[Any, dict[Any, None]] = {o: {} for o in outer}
    for o, i in zip(columns[0], columns[1], strict=True):
        seen[o][i] = None
    return [(o, sorted(seen[o], key=sort_key)) for o in outer]


def compute(spec: PivotSpec, source: Source, target_row: int) -> Layout:
    """Lay the pivot out. ``target_row`` is only used to check there is room for a filter."""
    for f, how in spec.values:
        check_value_field(source, f, how)
    for f in spec.rows:
        check_axis_field(source, f, "row", len(spec.rows) == 1)
    for f in spec.columns:
        check_axis_field(source, f, "column", False)
    for f in spec.filters:
        check_axis_field(source, f, "filter", False)
    for f, how in spec.values:
        caption = spec.data_caption(f, how)
        if caption in source.headers:
            raise PivotValidationError(
                f"The source already has a field called {caption!r}. "
                "Rename that column, because Excel needs the value caption to be unique."
            )

    n = source.n_records
    n_rows, n_cols, n_vals = len(spec.rows), len(spec.columns), len(spec.values)
    row_cols = [source.columns[source.index(f)] for f in spec.rows]
    col_cols = [source.columns[source.index(f)] for f in spec.columns]
    val_cols = [source.columns[source.index(f)] for f, _ in spec.values]
    row_groups = _groups(row_cols)
    col_groups = _groups(col_cols) if col_cols else []

    # Records for every row prefix and column prefix. A prefix of length 0 is a grand total.
    groups: dict[tuple[tuple[Any, ...], tuple[Any, ...]], list[int]] = {}
    for i in range(n):
        rk = tuple(c[i] for c in row_cols)
        ck = tuple(c[i] for c in col_cols)
        for a in range(n_rows + 1):
            for b in range(n_cols + 1):
                groups.setdefault((rk[:a], ck[:b]), []).append(i)

    def cell(rp: tuple[Any, ...], cp: tuple[Any, ...], k: int) -> Any:
        records = groups.get((rp, cp))
        if not records:
            return None
        f, how = spec.values[k]
        vals = [val_cols[k][i] for i in records if val_cols[k][i] is not None]
        return aggregate(how, vals, f)

    # Row entries: (label, row prefix, shows a value)
    entries: list[tuple[Any, tuple[Any, ...], bool]] = []
    for o, inners in row_groups:
        if n_rows == 1:
            entries.append((o, (o,), True))
        else:
            entries.append((o, (o,), spec.subtotals))
            entries.extend((inn, (o, inn), True) for inn in inners)

    # Data columns: (column prefix, value index, kind)
    dcols: list[tuple[tuple[Any, ...], int, str]] = []
    if n_cols == 0:
        dcols = [((), k, "item") for k in range(n_vals)]
    else:
        for o, inners in col_groups:
            if n_cols == 1:
                dcols.extend(((o,), k, "item") for k in range(n_vals))
            else:
                dcols.extend(((o, inn), 0, "item") for inn in inners)
                if spec.subtotals:
                    dcols.append(((o,), 0, "sub"))
        if spec.grand_total_column:
            dcols.extend(((), k, "grand") for k in range(n_vals))
    width = 1 + len(dcols)

    grid: list[list[Any]] = []
    if n_cols == 0:
        grid.append([spec.row_header] + [spec.caption(k) for k in range(n_vals)])
        first_header_row = 1 if n_vals == 1 else 0
        first_data_row = 1
    else:
        pad = [None] * (width - 2)
        grid.append([spec.caption(0) if n_vals == 1 else None, spec.column_header, *pad])
        top: list[Any] = [None]
        bottom: list[Any] = [spec.row_header]
        previous: Any = object()
        for cp, k, kind in dcols:
            if kind == "grand":
                top.append("Grand Total" if n_vals == 1 else f"Total {spec.caption(k)}")
                bottom.append(None)
                continue
            if kind == "sub":
                top.append(f"{label(cp[0])} Total")
                bottom.append(None)
                continue
            if n_cols == 1:
                top.append(label(cp[0]) if k == 0 else None)
                bottom.append(spec.caption(k) if n_vals > 1 else None)
            else:
                top.append(label(cp[0]) if cp[0] != previous else None)
                bottom.append(label(cp[1]))
                previous = cp[0]
        if n_cols == 1 and n_vals == 1:
            # One header row only: the items sit beside "Row Labels".
            grid.append([spec.row_header, *top[1:]])
            first_data_row = 2
        else:
            grid.extend([top, bottom])
            first_data_row = 3
        first_header_row = 1

    value_cells: dict[tuple[int, int], int] = {}

    def mark(show: bool) -> None:
        if show:
            for j, (_, k, _) in enumerate(dcols):
                value_cells[(len(grid) - 1, j + 1)] = k

    for lab, rp, show in entries:
        grid.append([label(lab)] + [cell(rp, cp, k) if show else None for cp, k, _ in dcols])
        mark(show)
    if spec.grand_total_row:
        grid.append(["Grand Total"] + [cell((), cp, k) for cp, k, _ in dcols])
        mark(True)

    page: list[list[Any]] = [[f, "(All)"] for f in spec.filters]
    if page and target_row < len(page) + 2:
        raise PivotValidationError(
            "Leave room above the pivot for the filter field: put the target at row "
            f"{len(page) + 2} or lower."
        )

    return Layout(
        height=len(grid),
        width=max(len(r) for r in grid),
        grid=grid,
        row_groups=row_groups,
        col_groups=col_groups,
        first_header_row=first_header_row,
        first_data_row=first_data_row,
        page=page,
        value_cells=value_cells,
    )


def cell_ref(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def excel_serial(value: dt.datetime) -> float:
    """Days since 1899-12-30, the number Excel stores for a date."""
    delta = value - dt.datetime(1899, 12, 30)
    return delta.days + delta.seconds / 86400
