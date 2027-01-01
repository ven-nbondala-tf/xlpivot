"""Compute a pivot in pure Python, laid out the way Excel lays it out after a refresh.

The layouts here match pivots written by Excel itself: one to six row fields, up to two column
fields, one to ten value fields, and any number of filter fields above the pivot.
"""

from __future__ import annotations

import datetime as dt
import math
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from typing import Any

from openpyxl.utils import get_column_letter

from xlpivot.dates import format_date
from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature
from xlpivot.model import PivotSpec
from xlpivot.selection import resolve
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
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"  # Excel prints true/false items as text
    return BLANK_LABEL if value is None else value


@dataclass
class RowEntry:
    """One row of the pivot: an item at some depth, a value caption, or the grand total."""

    kind: str  # "item", "leaf", "subtotal", "value", "grand" or "none"
    key: tuple[Any, ...]  # the row items down to this depth
    show: bool  # whether the row holds numbers
    k: int = 0  # value field number, for "value" and "grand" rows on values_on_rows
    labels: tuple[Any, ...] = ()  # the cells of the label columns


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
    order: dict[str, list[Any]] = field(default_factory=dict)  # items of each axis field, as shown
    page: list[list[Any]] = field(default_factory=list)  # cells above the pivot
    value_cells: dict[tuple[int, int], int] = field(default_factory=dict)  # (row, col) -> value k
    n_label_cols: int = 1

    @property
    def row_page_count(self) -> int:
        return len(self.page)


def _number(value: float | int) -> float | int:
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def _total(values: list[Any]) -> Any:
    """The sum of a group. Floats are added exactly, so the result does not depend on the order."""
    if all(isinstance(v, int) for v in values):
        return sum(values)
    return math.fsum(values)


DIV_ZERO = "#DIV/0!"  # what Excel shows where a share has a total of zero


def aggregate(how: str, values: list[Any], field_name: str) -> Any:
    """Aggregate the non-blank values of one group the way Excel does."""
    if not values:
        # Excel leaves the cell empty when a group has no numbers, for every aggregation.
        return None
    if how == "count":
        return len(values)
    if how == "sum":
        return _number(_total(values))
    if how == "average":
        return _number(_total(values) / len(values))
    return _number(min(values) if how == "min" else max(values))


def check_value_field(source: Source, field_name: str, how: str) -> None:
    """Refuse a value field the chosen aggregation cannot work on."""
    kinds = source.kinds[source.index(field_name)]
    if "d" in kinds:
        raise UnsupportedPivotFeature(f"a date field as a value ({field_name!r})")
    if how != "count" and "l" in kinds:
        raise UnsupportedPivotFeature(
            f"{how!r} of true/false values ({field_name!r})",
            "Use 'count' for a true/false field.",
            permanent=True,
        )
    if how != "count" and "s" in kinds:
        raise PivotValidationError(
            f"{field_name!r} holds text, so {how!r} does not work on it. Use 'count' instead."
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


def _col_paths(
    columns: list[list[Any]], rank: Callable[[int, Any], int], records: Sequence[int]
) -> list[tuple[Any, ...]]:
    """Distinct column items in display order, outer item first."""
    keys = {tuple(c[i] for c in columns) for i in records}
    return sorted(keys, key=lambda t: tuple(rank(d, v) for d, v in enumerate(t)))


def name_order(column: list[Any], order: str | None) -> list[Any]:
    """The items of a field sorted by name. Descending is the exact reverse of ascending."""
    items = sorted(distinct(column), key=sort_key)
    return items[::-1] if order == "descending" else items


def compute(spec: PivotSpec, source: Source, target_row: int) -> Layout:
    """Lay the pivot out. ``target_row`` is only used to check there is room for a filter."""
    for f, how in spec.values:
        check_value_field(source, f, how)
    for f, how in spec.values:
        caption = spec.data_caption(f, how)
        if caption in source.headers:
            raise PivotValidationError(
                f"The source already has a field called {caption!r}. "
                "Rename that column, because Excel needs the value caption to be unique."
            )

    n = source.n_records
    sel = resolve(spec, source)
    records: Sequence[int] = range(n) if sel.keep is None else sel.keep
    n_rows, n_cols, n_vals = len(spec.rows), len(spec.columns), len(spec.values)
    row_cols = [source.columns[source.index(f)] for f in spec.rows]
    col_cols = [source.columns[source.index(f)] for f in spec.columns]
    val_cols = [source.columns[source.index(f)] for f, _ in spec.values]

    # Records for every row prefix and column prefix. A prefix of length 0 is a grand total.
    groups: dict[tuple[tuple[Any, ...], tuple[Any, ...]], list[int]] = {}
    for i in records:
        rk = tuple(c[i] for c in row_cols)
        ck = tuple(c[i] for c in col_cols)
        for a in range(n_rows + 1):
            for b in range(n_cols + 1):
                groups.setdefault((rk[:a], ck[:b]), []).append(i)

    aggregates: dict[tuple[tuple[Any, ...], tuple[Any, ...], int], Any] = {}

    def cell(rp: tuple[Any, ...], cp: tuple[Any, ...], k: int) -> Any:
        """The aggregate of one group, worked out once however often it is asked for."""
        key = (rp, cp, k)
        if key not in aggregates:
            records = groups.get((rp, cp))
            if not records:
                aggregates[key] = None
            else:
                f, how = spec.values[k]
                vals = [val_cols[k][i] for i in records if val_cols[k][i] is not None]
                aggregates[key] = aggregate(how, vals, f)
        return aggregates[key]

    def shown_cell(rp: tuple[Any, ...], cp: tuple[Any, ...], k: int) -> Any:
        """The cell as Excel shows it: a share of the total, column or row when asked."""
        option = spec.shows[k] if k < len(spec.shows) else None
        if option is None:
            return cell(rp, cp, k)
        base = {
            "percent_of_total": ((), ()),
            "percent_of_column": ((), cp),
            "percent_of_row": (rp, ()),
        }[option]
        whole = cell(base[0], base[1], k)
        if not whole:
            return DIV_ZERO  # Excel shows #DIV/0! when the total is zero or empty
        part = cell(rp, cp, k)
        return 0 if part is None else part / whole

    def title(field_name: str, item: Any) -> Any:
        """An item as it reads in a subtotal title: a date in the source column's format."""
        if isinstance(item, dt.datetime):
            return format_date(item, source.formats[source.index(field_name)])
        return label(item)

    # Item order of each row and column field. Excel sorts by value with ties in the order the
    # items first appear in the source for descending, and the exact reverse for ascending.
    shown: dict[str, list[Any]] = {}
    for fname in (*spec.rows, *spec.columns):
        chosen = spec.sort_of(fname)
        column = source.columns[source.index(fname)]
        if chosen is not None and chosen[1]:
            totals: dict[Any, Any] = {item: cell((item,), (), 0) for item in distinct(column)}
            if any(t is None for t in totals.values()):
                raise PivotValidationError(
                    f"Sorting by value needs a number for every item of {fname!r}. "
                    "Sort by name instead."
                )
            ranked = sorted(totals, key=lambda it: totals[it], reverse=True)
            shown[fname] = ranked[::-1] if chosen[0] == "ascending" else ranked
        else:
            glevel = source.group_level(fname)
            if glevel is not None:
                places = {v: i for i, v in enumerate(source.group.items(glevel))}
                shown[fname] = sorted(distinct(column), key=places.__getitem__)
            else:
                shown[fname] = name_order(column, chosen[0] if chosen else None)
    place = {
        d: {v: p for p, v in enumerate(shown[f])} for d, f in enumerate((*spec.rows, *spec.columns))
    }

    def row_rank(d: int, v: Any) -> int:
        return place[d][v]

    def col_rank(d: int, v: Any) -> int:
        return place[len(spec.rows) + d][v]

    # Rows
    layout_name = spec.layout
    n_lab = n_rows if layout_name != "compact" and n_rows else 1
    values_col = layout_name != "compact" and spec.values_on_rows  # Values is a label column too
    if values_col:
        n_lab += 1
    # With the values on rows Excel always lists the subtotals after the group.
    bottom = layout_name == "tabular" or spec.subtotal_position == "bottom" or spec.values_on_rows
    col_vals = 1 if spec.values_on_rows else n_vals  # value fields that repeat across columns

    def value_labels(key: tuple[Any, ...], k: int, first: bool) -> tuple[Any, ...]:
        """Label cells of one value row when Values is a label column of its own."""
        line: list[Any] = [None] * n_lab
        before = last_leaf[0]
        for d, value in enumerate(key):
            same = before is not None and key[: d + 1] == before[: d + 1]
            if spec.repeat_labels or (first and layout_name == "tabular" and not same):
                line[d] = label(value)
        if first:
            last_leaf[0] = key
        line[n_lab - 1] = spec.caption(k)
        return tuple(line)

    def labels_at(col: int, text: Any, ancestors: tuple[Any, ...] = ()) -> tuple[Any, ...]:
        line: list[Any] = [None] * n_lab
        if spec.repeat_labels and layout_name != "compact":
            for d, value in enumerate(ancestors[:col]):
                line[d] = label(value)  # "repeat all item labels" fills the columns to the left
        line[col] = text
        return tuple(line)

    rows: list[RowEntry] = []
    if n_rows == 0:
        rows.append(RowEntry("none", (), True, labels=labels_at(0, spec.caption(0))))
    else:
        leaf_keys = sorted(
            {tuple(c[i] for c in row_cols) for i in records},
            key=lambda t: tuple(row_rank(d, v) for d, v in enumerate(t)),
        )
        last_leaf: list[tuple[Any, ...] | None] = [None]

        tree: dict[tuple[Any, ...], dict[Any, None]] = {}
        for k_ in leaf_keys:
            for d_ in range(n_rows):
                tree.setdefault(k_[:d_], {})[k_[d_]] = None

        def children(prefix: tuple[Any, ...]) -> list[Any]:
            return list(tree[prefix])

        def walk(prefix: tuple[Any, ...]) -> None:
            depth = len(prefix)
            on = depth < n_rows - 1 and spec.subtotal(spec.rows[depth])
            col = depth if layout_name == "outline" else 0
            for item in children(prefix):
                key = (*prefix, item)
                if depth == n_rows - 1 and values_col:
                    if layout_name != "tabular":
                        rows.append(
                            RowEntry("item", key, False, labels=labels_at(col, label(item), prefix))
                        )
                    for k in range(n_vals):
                        rows.append(
                            RowEntry("value", key, True, k, labels=value_labels(key, k, k == 0))
                        )
                    continue
                if depth == n_rows - 1:
                    if layout_name == "tabular":
                        lab: list[Any] = [None] * n_lab
                        before = last_leaf[0]
                        for d in range(n_rows):
                            if (
                                spec.repeat_labels
                                or before is None
                                or key[: d + 1] != before[: d + 1]
                            ):
                                lab[d] = label(key[d])
                        last_leaf[0] = key
                        rows.append(RowEntry("leaf", key, True, labels=tuple(lab)))
                    else:
                        rows.append(
                            RowEntry(
                                "item",
                                key,
                                not spec.values_on_rows,
                                labels=labels_at(col, label(item), prefix),
                            )
                        )
                        if spec.values_on_rows:
                            rows.extend(RowEntry("value", key, True, k) for k in range(n_vals))
                    continue
                if layout_name != "tabular":
                    rows.append(
                        RowEntry(
                            "item",
                            key,
                            on and not bottom,
                            labels=labels_at(col, label(item), prefix),
                        )
                    )
                walk(key)
                if on and bottom and spec.values_on_rows:
                    for k in range(n_vals):
                        text = f"{title(spec.rows[depth], item)} {spec.caption(k)}"
                        at = depth if layout_name == "tabular" else col
                        rows.append(
                            RowEntry("subtotal", key, True, k, labels=labels_at(at, text, prefix))
                        )
                elif on and bottom:
                    text = f"{title(spec.rows[depth], item)} Total"
                    rows.append(
                        RowEntry(
                            "subtotal",
                            key,
                            True,
                            labels=labels_at(
                                depth if layout_name == "tabular" else col, text, prefix
                            ),
                        )
                    )

        walk(())
        if spec.grand_total_row:
            if spec.values_on_rows:
                rows.extend(RowEntry("grand", (), True, k) for k in range(n_vals))
            else:
                rows.append(RowEntry("grand", (), True))

    # Data columns: (column prefix, value index, kind)
    dcols: list[tuple[tuple[Any, ...], int, str]] = []
    if n_cols == 0:
        dcols = (
            [((), 0, "item")] if spec.values_on_rows else [((), k, "item") for k in range(n_vals)]
        )
    else:
        paths = _col_paths(col_cols, col_rank, records)
        outers = list(dict.fromkeys(p[0] for p in paths))
        for o in outers:
            for p in paths:
                if p[0] == o:
                    dcols.extend((p, k, "item") for k in range(col_vals))
            if n_cols == 2 and spec.subtotal(spec.columns[0]):
                dcols.extend(((o,), k, "sub") for k in range(col_vals))
        if spec.grand_total_column:
            dcols.extend(((), k, "grand") for k in range(col_vals))
    width = n_lab + len(dcols)

    grid: list[list[Any]] = []
    levels = n_cols + (1 if col_vals > 1 else 0)
    # Outline and tabular layouts head every label column with its field name. Only the compact
    # layout has the single "Row Labels" column, and only it can carry a custom caption.
    first = spec.rows[0] if layout_name != "compact" and n_rows else spec.row_header
    names = [first, *spec.rows[1 : n_lab - values_col]] if n_rows else [spec.row_header]
    if values_col and n_rows:
        names.append("Values")
    classic_flat = spec.classic and n_cols == 0 and not spec.values_on_rows
    if n_cols == 0:
        if spec.values_on_rows:
            grid.append([*names, "Total" if spec.classic else None])
        elif classic_flat and n_vals > 1:  # a Values heading above the value captions
            top: list[Any] = [None] * width
            top[n_lab] = "Values"
            grid.append(top)
            grid.append([*names] + [spec.caption(k) for k in range(n_vals)])
        elif classic_flat:
            top = [None] * width
            top[0] = spec.caption(0) if n_rows else None
            grid.append(top)
            grid.append([*names, "Total"])
        else:
            grid.append([*names] + [spec.caption(k) for k in range(n_vals)])
        if classic_flat and n_vals > 1:
            first_header_row, first_data_row = 1, 2
        elif classic_flat:
            first_header_row = first_data_row = 2
        else:
            first_header_row = 1 if n_vals == 1 or spec.values_on_rows else 0
            first_data_row = 1
    else:
        head: list[list[Any]] = [[None] * width for _ in range(levels + 1)]
        if col_vals == 1 and n_rows and not spec.values_on_rows:
            head[0][0] = spec.caption(0)
        if layout_name == "compact":
            head[0][n_lab] = spec.column_header
        else:  # field names across the top, then Values when several values share the columns
            heads = [*spec.columns, *(["Values"] if col_vals > 1 else [])]
            for j, text in enumerate(heads[: width - n_lab]):
                head[0][n_lab + j] = text
        if n_rows:
            head[levels][:n_lab] = names
        previous_col: tuple[Any, ...] | None = None
        for j, (cp, k, kind) in enumerate(dcols, start=n_lab):
            if kind == "grand":
                head[1][j] = "Grand Total" if col_vals == 1 else f"Total {spec.caption(k)}"
                previous_col = None
            elif kind == "sub":
                name = title(spec.columns[0], cp[0])
                head[1][j] = f"{name} Total" if col_vals == 1 else f"{name} {spec.caption(k)}"
                previous_col = None
            else:
                for level in range(n_cols):
                    if previous_col is None or cp[: level + 1] != previous_col[: level + 1]:
                        head[1 + level][j] = label(cp[level])
                previous_col = cp
                if col_vals > 1:
                    head[levels][j] = spec.caption(k)
        grid.extend(head)
        first_header_row = 1
        first_data_row = levels + 1

    value_cells: dict[tuple[int, int], int] = {}
    for entry in rows:
        r = len(grid)
        if entry.kind == "value" and not entry.labels:
            line: list[Any] = [spec.caption(entry.k)]
        elif entry.kind == "grand":
            text = (
                "Grand Total"
                if not spec.values_on_rows or n_vals == 1
                else f"Total {spec.caption(entry.k)}"
            )
            line = [text]
        else:
            line = list(entry.labels)
        line += [None] * (n_lab - len(line))
        for j, (cp, k, _) in enumerate(dcols, start=n_lab):
            if not entry.show:
                line.append(None)
                continue
            kk = entry.k if spec.values_on_rows else k
            line.append(shown_cell(entry.key if entry.kind != "grand" else (), cp, kk))
            value_cells[(r, j)] = kk
        grid.append(line)

    def page_text(f: str) -> Any:
        picked = sel.picked.get(f)
        if picked is None:
            return "(All)"
        if len(picked) > 1:
            return "(Multiple Items)"
        return title(f, distinct(source.columns[source.index(f)])[picked[0]])

    page: list[list[Any]] = [[f, page_text(f)] for f in spec.filters]
    if page and target_row < len(page) + 2:
        n = len(page)
        raise PivotValidationError(
            f"{n} filter field{'s' if n > 1 else ''} need{'' if n > 1 else 's'} "
            f"{n} row{'s' if n > 1 else ''} above the pivot, plus one empty row. "
            f"Put the target in row {n + 2} or lower, for example A{n + 2}. "
            f"It is in row {target_row}."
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
        n_label_cols=n_lab,
        order=shown,
    )


def cell_ref(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def excel_serial(value: dt.datetime) -> float:
    """Days since 1899-12-30, the number Excel stores for a date."""
    delta = value - dt.datetime(1899, 12, 30)
    return delta.days + delta.seconds / 86400
