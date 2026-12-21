"""The pivot request as plain data, and the checks that need no workbook."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

SUPPORTED_AGGREGATIONS = ("sum", "count", "average", "min", "max")

# Aggregations Excel has but xlpivot 0.1 does not write. Each one is named in the error.
_KNOWN_UNSUPPORTED_AGGREGATIONS = (
    "product",
    "countnums",
    "stddev",
    "stddevp",
    "var",
    "varp",
)


@dataclass(frozen=True)
class PivotSpec:
    """What the caller asked for, checked before anything is written."""

    name: str
    rows: tuple[str, ...]
    columns: tuple[str, ...]
    values: tuple[tuple[str, str], ...]
    filters: tuple[str, ...]
    row_grand_totals: bool = True
    column_grand_totals: bool = True
    subtotals: bool = True

    def fields(self) -> tuple[str, ...]:
        """Every source field the pivot uses, in the order given, without repeats."""
        seen: dict[str, None] = {}
        for field in (*self.rows, *self.columns, *self.filters, *(f for f, _ in self.values)):
            seen.setdefault(field, None)
        return tuple(seen)


def build_spec(
    *,
    name: str,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Mapping[str, str],
    filters: Sequence[str] = (),
    row_grand_totals: bool = True,
    column_grand_totals: bool = True,
    subtotals: bool = True,
) -> PivotSpec:
    """Check the request and return it as a ``PivotSpec``.

    Raises ``PivotValidationError`` for a request that is wrong, and
    ``UnsupportedPivotFeature`` for an aggregation Excel has but xlpivot does not write.
    """
    for label, group in (("rows", rows), ("columns", columns), ("filters", filters)):
        if isinstance(group, str):
            raise PivotValidationError(
                f"{label} must be a list of field names, not one string. Use [{group!r}]."
            )
    if not name or not name.strip():
        raise PivotValidationError("The pivot needs a name.")
    if len(name) > 255:
        raise PivotValidationError("The pivot name must be 255 characters or fewer.")
    if not rows and not columns:
        raise PivotValidationError("The pivot needs at least one row field or column field.")
    if not values:
        raise PivotValidationError("The pivot needs at least one value field.")

    axis_fields = [*rows, *columns, *filters]
    repeated = sorted({f for f in axis_fields if axis_fields.count(f) > 1})
    if repeated:
        raise PivotValidationError(
            f"A field can sit on one axis only. Used more than once: {', '.join(repeated)}."
        )

    pairs: list[tuple[str, str]] = []
    for field, how in values.items():
        key = how.lower() if isinstance(how, str) else how
        if key in _KNOWN_UNSUPPORTED_AGGREGATIONS:
            raise UnsupportedPivotFeature(
                f"the {how!r} aggregation",
                f"Use one of: {', '.join(SUPPORTED_AGGREGATIONS)}.",
            )
        if key not in SUPPORTED_AGGREGATIONS:
            raise PivotValidationError(
                f"Unknown aggregation {how!r} for {field!r}. "
                f"Use one of: {', '.join(SUPPORTED_AGGREGATIONS)}."
            )
        pairs.append((field, key))

    return PivotSpec(
        name=name,
        rows=tuple(rows),
        columns=tuple(columns),
        values=tuple(pairs),
        filters=tuple(filters),
        row_grand_totals=row_grand_totals,
        column_grand_totals=column_grand_totals,
        subtotals=subtotals,
    )
