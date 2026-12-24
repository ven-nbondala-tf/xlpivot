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
class RowEntry:
    """One row of the pivot: an item at some depth, a value caption, or the grand total."""

    kind: str  # "item", "value", "grand" or "none"
    key: tuple[Any, ...]  # the row items down to this depth
    show: bool  # whether the row holds numbers
    k: int = 0  # value field number, for "value" and "grand" rows on values_on_rows


@dataclass
class Layout:
    """The finished pivot: where it sits, what its cells hold, and what the XML needs."""

    height: int
    width: int
    grid: list[list[Any]]  # pivot area, row by row, relative to the target cell
    rows: list[RowEntry]
    cols: list[tuple[tuple[Any, ...], int, str]]  # column prefix, value index, kind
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


def _tree(columns: list[list[Any]]) -> list[tuple[Any, ...]]:
    """Every distinct row prefix in display order: each item, then what sits under it."""
    keys = {tuple(c[i] for c in columns) for i in range(len(columns[0]))}
    ordered = sorted(keys, key=lambda t: tuple(sort_key(v) for v in t))
    out: list[tuple[Any, ...]] = []
    seen: set[tuple[Any, ...]] = set()
    for key in ordered:
        for depth in range(1, len(key) + 1):
            if key[:depth] not in seen:
                seen.add(key[:depth])
                out.append(key[:depth])
    return out


def _col_paths(columns: list[list[Any]]) -> list[tuple[Any, ...]]:
    """Distinct column items in display order, outer item first."""
    keys = {tuple(c[i] for c in columns) for i in range(len(columns[0]))}
    return sorted(keys, key=lambda t: tuple(sort_key(v) for v in t))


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

    # Rows
    rows: list[RowEntry] = []
    if n_rows == 0:
        rows.append(RowEntry("none", (), True))
    else:
        for key in _tree(row_cols):
            leaf = len(key) == n_rows
            show = (leaf or spec.subtotal(spec.rows[len(key) - 1])) and not spec.values_on_rows
            rows.append(RowEntry("item", key, show))
            if leaf and spec.values_on_rows:
                rows.extend(RowEntry("value", key, True, k) for k in range(n_vals))
        if spec.grand_total_row:
            if spec.values_on_rows:
                rows.extend(RowEntry("grand", (), True, k) for k in range(n_vals))
            else:
                rows.append(RowEntry("grand", (), True))

    # Data columns: (column prefix, value index, kind)
    dcols: list[tuple[tuple[Any, ...], int, str]] = []
    if n_cols == 0 or spec.values_on_rows:
        dcols = (
            [((), 0, "item")] if spec.values_on_rows else [((), k, "item") for k in range(n_vals)]
        )
    else:
        paths = _col_paths(col_cols)
        outers = list(dict.fromkeys(p[0] for p in paths))
        for o in outers:
            for p in paths:
                if p[0] == o:
                    dcols.extend((p, k, "item") for k in range(n_vals))
            if n_cols == 2 and spec.subtotal(spec.columns[0]):
                dcols.extend(((o,), k, "sub") for k in range(n_vals))
        if spec.grand_total_column:
            dcols.extend(((), k, "grand") for k in range(n_vals))
    width = 1 + len(dcols)

    grid: list[list[Any]] = []
    levels = n_cols + (1 if n_vals > 1 else 0)
    if n_cols == 0 or spec.values_on_rows:
        if spec.values_on_rows:
            grid.append([spec.row_header, None])
        else:
            grid.append([spec.row_header] + [spec.caption(k) for k in range(n_vals)])
        first_header_row = 1 if n_vals == 1 or spec.values_on_rows else 0
        first_data_row = 1
    else:
        head: list[list[Any]] = [[None] * width for _ in range(levels + 1)]
        if n_vals == 1 and n_rows:
            head[0][0] = spec.caption(0)
        head[0][1] = spec.column_header
        if n_rows:
            head[levels][0] = spec.row_header
        previous: tuple[Any, ...] | None = None
        for j, (cp, k, kind) in enumerate(dcols, start=1):
            if kind == "grand":
                head[1][j] = "Grand Total" if n_vals == 1 else f"Total {spec.caption(k)}"
                previous = None
            elif kind == "sub":
                name = label(cp[0])
                head[1][j] = f"{name} Total" if n_vals == 1 else f"{name} {spec.caption(k)}"
                previous = None
            else:
                for level in range(n_cols):
                    if previous is None or cp[: level + 1] != previous[: level + 1]:
                        head[1 + level][j] = label(cp[level])
                previous = cp
                if n_vals > 1:
                    head[levels][j] = spec.caption(k)
        grid.extend(head)
        first_header_row = 1
        first_data_row = levels + 1

    value_cells: dict[tuple[int, int], int] = {}
    for entry in rows:
        r = len(grid)
        if entry.kind == "none":
            line: list[Any] = [spec.caption(0)]
        elif entry.kind == "item":
            line = [label(entry.key[-1])]
        elif entry.kind == "value":
            line = [spec.caption(entry.k)]
        else:
            line = [
                "Grand Total"
                if not spec.values_on_rows or n_vals == 1
                else (f"Total {spec.caption(entry.k)}")
            ]
        for j, (cp, k, _) in enumerate(dcols, start=1):
            if not entry.show:
                line.append(None)
                continue
            kk = entry.k if spec.values_on_rows else k
            line.append(cell(entry.key if entry.kind != "grand" else (), cp, kk))
            value_cells[(r, j)] = kk
        grid.append(line)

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
        rows=rows,
        cols=dcols,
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
