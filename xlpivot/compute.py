"""Compute a pivot in pure Python, laid out the way Excel lays it out after a refresh.

The layouts here match pivots written by Excel itself: one row field, with or without one
column field, one or several value fields, and an optional filter field above the pivot.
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
    row_items: list[Any]  # row field values in display order
    col_items: list[Any]  # column field values in display order (empty without a column field)
    first_header_row: int
    first_data_row: int
    page: list[list[Any]] = field(default_factory=list)  # cells above the pivot

    @property
    def row_page_count(self) -> int:
        return len(self.page)


def _number(value: float | int) -> float | int:
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def aggregate(how: str, values: list[Any], field_name: str) -> Any:
    """Aggregate the non-blank values of one group the way Excel does."""
    if how == "count":
        return len(values)
    if how == "sum":
        return _number(sum(values)) if values else 0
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


def check_axis_field(source: Source, field_name: str) -> None:
    """Refuse axis fields whose Excel layout has not been checked against Excel."""
    kinds = source.kinds[source.index(field_name)]
    if "d" in kinds:
        raise UnsupportedPivotFeature(
            f"a date field as a row, column or filter ({field_name!r})",
            "Excel may group dates. Use the date as a plain source column for now.",
        )


def compute(spec: PivotSpec, source: Source, target_row: int) -> Layout:
    """Lay the pivot out. ``target_row`` is only used to check there is room for a filter."""
    for f, how in spec.values:
        check_value_field(source, f, how)
    for f in (*spec.rows, *spec.columns, *spec.filters):
        check_axis_field(source, f)
    for f, how in spec.values:
        caption = spec.data_caption(f, how)
        if caption in source.headers:
            raise PivotValidationError(
                f"The source already has a field called {caption!r}. "
                "Rename that column, because Excel needs the value caption to be unique."
            )

    n = source.n_records
    row_col = source.columns[source.index(spec.rows[0])]
    row_items = sorted(distinct(row_col), key=sort_key)
    col_items: list[Any] = []
    col_col: list[Any] = []
    if spec.columns:
        col_col = source.columns[source.index(spec.columns[0])]
        col_items = sorted(distinct(col_col), key=sort_key)
    val_cols = [source.columns[source.index(f)] for f, _ in spec.values]

    def cell(records: list[int], k: int) -> Any:
        f, how = spec.values[k]
        vals = [val_cols[k][i] for i in records if val_cols[k][i] is not None]
        return aggregate(how, vals, f) if records else None

    by_row: dict[Any, list[int]] = {v: [] for v in row_items}
    by_col: dict[Any, list[int]] = {v: [] for v in col_items}
    by_both: dict[tuple[Any, Any], list[int]] = {}
    for i in range(n):
        by_row[row_col[i]].append(i)
        if spec.columns:
            by_col[col_col[i]].append(i)
            by_both.setdefault((row_col[i], col_col[i]), []).append(i)
    everything = list(range(n))

    grid: list[list[Any]] = []
    if not spec.columns:
        k_values = len(spec.values)
        head = ["Row Labels"] + [spec.caption(k) for k in range(k_values)]
        grid.append(head)
        for v in row_items:
            grid.append([label(v)] + [cell(by_row[v], k) for k in range(k_values)])
        if spec.grand_total_row:
            grid.append(["Grand Total"] + [cell(everything, k) for k in range(k_values)])
        first_header_row = 1 if k_values == 1 else 0
        first_data_row = 1
    else:
        f, how = spec.values[0]
        width = 1 + len(col_items) + (1 if spec.grand_total_column else 0)
        grid.append([spec.caption(0), "Column Labels"] + [None] * (width - 2))
        head = ["Row Labels"] + [label(c) for c in col_items]
        if spec.grand_total_column:
            head.append("Grand Total")
        grid.append(head)
        for v in row_items:
            line = [label(v)] + [cell(by_both.get((v, c), []), 0) for c in col_items]
            if spec.grand_total_column:
                line.append(cell(by_row[v], 0))
            grid.append(line)
        if spec.grand_total_row:
            line = ["Grand Total"] + [cell(by_col[c], 0) for c in col_items]
            if spec.grand_total_column:
                line.append(cell(everything, 0))
            grid.append(line)
        first_header_row = 1
        first_data_row = 2

    page: list[list[Any]] = []
    for f in spec.filters:
        page.append([f, "(All)"])
    if page and target_row < len(page) + 2:
        raise PivotValidationError(
            "Leave room above the pivot for the filter field: put the target at row "
            f"{len(page) + 2} or lower."
        )

    return Layout(
        height=len(grid),
        width=max(len(r) for r in grid),
        grid=grid,
        row_items=row_items,
        col_items=col_items,
        first_header_row=first_header_row,
        first_data_row=first_data_row,
        page=page,
    )


def cell_ref(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def excel_serial(value: dt.datetime) -> float:
    """Days since 1899-12-30, the number Excel stores for a date."""
    delta = value - dt.datetime(1899, 12, 30)
    return delta.days + delta.seconds / 86400
