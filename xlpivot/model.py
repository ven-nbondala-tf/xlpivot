"""The pivot request as plain data, and the checks that need no workbook."""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

SUPPORTED_AGGREGATIONS = ("sum", "count", "average", "min", "max")
DEFAULT_STYLE = "PivotStyleLight16"

# Excel names these data fields "Sum of Revenue", "Count of Revenue", and so on.
CAPTIONS = {
    "sum": "Sum",
    "count": "Count",
    "average": "Average",
    "min": "Min",
    "max": "Max",
}

_STYLE = re.compile(r"^PivotStyle(Light|Medium|Dark)(\d{1,2})$")

# Aggregations Excel has but xlpivot does not write. Each one is named in the error.
_KNOWN_UNSUPPORTED_AGGREGATIONS = ("product", "countnums", "stddev", "stddevp", "var", "varp")


@dataclass(frozen=True)
class PivotSpec:
    """What the caller asked for, checked before anything is written."""

    name: str
    rows: tuple[str, ...]
    columns: tuple[str, ...]
    values: tuple[tuple[str, str], ...]
    filters: tuple[str, ...]
    grand_total_row: bool = True
    grand_total_column: bool = True
    subtotals: bool = True
    style: str = DEFAULT_STYLE
    captions: tuple[str, ...] = ()  # value captions read from a file, when not the default

    def fields(self) -> tuple[str, ...]:
        """Every source field the pivot uses, in the order given, without repeats."""
        seen: dict[str, None] = {}
        for field in (*self.rows, *self.columns, *self.filters, *(f for f, _ in self.values)):
            seen.setdefault(field, None)
        return tuple(seen)

    def data_caption(self, field: str, aggregation: str) -> str:
        return f"{CAPTIONS[aggregation]} of {field}"

    def caption(self, k: int) -> str:
        """The caption of value field number ``k``."""
        if self.captions:
            return self.captions[k]
        return self.data_caption(*self.values[k])


def _check_style(style: str) -> None:
    match = _STYLE.match(style)
    if not match or not 1 <= int(match.group(2)) <= 28:
        raise PivotValidationError(
            f"Unknown pivot style {style!r}. Use a built-in name such as {DEFAULT_STYLE}, "
            "from PivotStyleLight1 to PivotStyleLight28, PivotStyleMedium1 to PivotStyleMedium28, "
            "or PivotStyleDark1 to PivotStyleDark28."
        )


def _value_items(values: Any) -> list[tuple[str, Any]]:
    """The value fields as (field, aggregation) pairs, from a dict or a list of pairs."""
    if isinstance(values, Mapping):
        return list(values.items())
    if isinstance(values, (list, tuple)) and all(
        isinstance(v, (tuple, list)) and len(v) == 2 for v in values
    ):
        return [(v[0], v[1]) for v in values]
    raise PivotValidationError(
        "values must be a dict such as {'Revenue': 'sum'}, or a list of pairs such as "
        "[('Revenue', 'sum'), ('Revenue', 'count')]."
    )


def check_layout(
    rows: Sequence[object],
    columns: Sequence[object],
    n_values: int,
    filters: Sequence[object],
    subtotals: bool,
) -> None:
    """Refuse a shape of pivot that has not been compared with a pivot made by Excel."""
    if len(rows) > 2:
        raise UnsupportedPivotFeature("more than two row fields", "Use at most two row fields.")
    if len(columns) > 2:
        raise UnsupportedPivotFeature(
            "more than two column fields", "Use at most two column fields."
        )
    if len(filters) > 2:
        raise UnsupportedPivotFeature(
            "more than two filter fields", "Use at most two filter fields."
        )
    if len(rows) == 2 and (columns or n_values > 1):
        raise UnsupportedPivotFeature(
            "two row fields together with a column field or several value fields",
            "With two row fields, use one value field and no column field.",
        )
    if len(columns) == 2 and n_values > 1:
        raise UnsupportedPivotFeature(
            "two column fields together with several value fields",
            "Use one value field, or one column field.",
        )
    if len(columns) == 2 and not subtotals:
        raise UnsupportedPivotFeature(
            "subtotals turned off with two column fields",
            "Subtotals can be turned off for two row fields only.",
        )
    if columns and n_values > 2:
        raise UnsupportedPivotFeature(
            "a column field together with more than two value fields",
            "Use at most two value fields with a column field.",
        )


def build_spec(
    *,
    name: str,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Mapping[str, str] | Sequence[tuple[str, str]],
    filters: Sequence[str] = (),
    grand_total_row: bool = True,
    grand_total_column: bool = True,
    subtotals: bool = True,
    style: str = DEFAULT_STYLE,
) -> PivotSpec:
    """Check the request and return it as a ``PivotSpec``.

    Raises ``PivotValidationError`` for a request that is wrong, and
    ``UnsupportedPivotFeature`` for something valid in Excel that xlpivot does not write yet.
    """
    for label, group in (("rows", rows), ("columns", columns), ("filters", filters)):
        if isinstance(group, str):
            raise PivotValidationError(
                f"{label} must be a list of field names, not one string. Use [{group!r}]."
            )
    if not isinstance(name, str):
        raise PivotValidationError(f"The pivot name must be text. Found {name!r}.")
    if not name or not name.strip():
        raise PivotValidationError("The pivot needs a name.")
    if any(ord(ch) < 32 for ch in name):
        raise PivotValidationError("The pivot name holds a control character. Remove it.")
    if len(name) > 255:
        raise PivotValidationError("The pivot name must be 255 characters or fewer.")
    if not rows:
        raise PivotValidationError("The pivot needs at least one row field.")
    items = _value_items(values)
    if not items:
        raise PivotValidationError("The pivot needs at least one value field.")
    _check_style(style)

    axis_fields = [*rows, *columns, *filters]
    repeated = sorted({f for f in axis_fields if axis_fields.count(f) > 1})
    if repeated:
        raise PivotValidationError(
            f"A field can sit on one axis only. Used more than once: {', '.join(repeated)}."
        )
    on_both = sorted(set(axis_fields) & {f for f, _ in items})
    if on_both:
        raise UnsupportedPivotFeature(
            f"a field used as a row, column or filter and also as a value ({', '.join(on_both)})",
            "Copy the column in the source and use the copy as the value.",
        )

    pairs: list[tuple[str, str]] = []
    for field, how in items:
        key = how.lower() if isinstance(how, str) else how
        if key in _KNOWN_UNSUPPORTED_AGGREGATIONS:
            raise UnsupportedPivotFeature(
                f"the {how!r} aggregation", f"Use one of: {', '.join(SUPPORTED_AGGREGATIONS)}."
            )
        if key not in SUPPORTED_AGGREGATIONS:
            raise PivotValidationError(
                f"Unknown aggregation {how!r} for {field!r}. "
                f"Use one of: {', '.join(SUPPORTED_AGGREGATIONS)}."
            )
        pairs.append((field, key))
    if len(set(pairs)) != len(pairs):
        raise PivotValidationError("The same field and aggregation appear twice in values.")

    check_layout(rows, columns, len(pairs), filters, subtotals)

    return PivotSpec(
        name=name,
        rows=tuple(rows),
        columns=tuple(columns),
        values=tuple(pairs),
        filters=tuple(filters),
        grand_total_row=grand_total_row,
        grand_total_column=grand_total_column,
        subtotals=subtotals,
        style=style,
    )
