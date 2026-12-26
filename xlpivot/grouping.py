"""Grouping a date field by years, quarters and months, as Excel's Group Field does.

Excel adds one cache field for each level, after the source fields. A level holds no data of its
own: it is a list of group items, and every date falls into one of them. The pivot uses the level
fields as its row or column fields and no longer uses the date field itself.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass
from typing import Any

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

# The order of the cache fields Excel appends: smallest period first.
LEVELS = ("months", "quarters", "years")
_TITLE = {"months": "Months", "quarters": "Quarters", "years": "Years"}
_MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()


def level_name(level: str, field: str) -> str:
    """The name Excel gives the cache field of one level, for example ``Years (Date)``."""
    return f"{_TITLE[level]} ({field})"


def outer_first(levels: tuple[str, ...]) -> tuple[str, ...]:
    """The levels in the order they show on an axis: years, then quarters, then months."""
    return tuple(reversed(levels))


def _short(day: dt.datetime) -> str:
    """A date as Excel words the ends of a range in an English workbook: ``2/10/23``."""
    return f"{day.month}/{day.day}/{day.year % 100:02d}"


@dataclass(frozen=True)
class DateGroup:
    """One grouped date field: which levels, and the date range Excel saves with them."""

    field: str
    levels: tuple[str, ...]  # in LEVELS order
    start: dt.datetime  # the first date
    end: dt.datetime  # the day after the last date

    def names(self) -> list[str]:
        return [level_name(level, self.field) for level in self.levels]

    def items(self, level: str) -> list[str]:
        """Every group item of a level, in Excel's order, with the two end items."""
        if level == "months":
            body = list(_MONTHS)
        elif level == "quarters":
            body = [f"Qtr{q}" for q in range(1, 5)]
        else:
            body = [str(y) for y in range(self.start.year, self.end.year + 1)]
        return [f"<{_short(self.start)}", *body, f">{_short(self.end)}"]

    def label(self, level: str, day: dt.datetime) -> str:
        if level == "months":
            return _MONTHS[day.month - 1]
        if level == "quarters":
            return f"Qtr{(day.month - 1) // 3 + 1}"
        return str(day.year)

    def level_of(self, name: str) -> str | None:
        for level, own in zip(self.levels, self.names(), strict=True):
            if own == name:
                return level
        return None


def check_levels(field: object, levels: object) -> tuple[str, ...]:
    """The requested levels, in any case, as a tuple in Excel's order."""
    if isinstance(levels, str) or not hasattr(levels, "__iter__"):
        raise PivotValidationError(
            "group_dates must name the levels for each field, for example "
            "{'Date': ['years', 'months']}."
        )
    chosen: set[str] = set()
    for level in levels:
        word = level.lower() if isinstance(level, str) else level
        if word not in LEVELS:
            raise PivotValidationError(
                f"group_dates levels for {field!r} must be 'years', 'quarters' or 'months'. "
                f"Found {level!r}."
            )
        if word in chosen:
            raise PivotValidationError(f"group_dates names {word!r} twice for {field!r}.")
        chosen.add(word)
    if not chosen:
        raise PivotValidationError(f"group_dates for {field!r} names no level.")
    return tuple(level for level in LEVELS if level in chosen)


def make_group(field: str, levels: tuple[str, ...], column: list[object]) -> DateGroup:
    """Check the date column can be grouped and work out Excel's date range."""
    days = [v for v in column if v is not None]
    if len(days) != len(column) or not all(isinstance(v, dt.datetime) for v in days):
        raise UnsupportedPivotFeature(
            f"grouping dates in {field!r} when the column has blanks or other values",
            "Fill the blanks or use a column that holds only dates.",
        )
    dates: list[dt.datetime] = days  # type: ignore[assignment]
    if any(d.time() != dt.time(0) for d in dates):
        raise UnsupportedPivotFeature(
            f"grouping dates in {field!r} when a date has a time of day",
            "Use whole days, for example by removing the time in the source.",
        )
    return DateGroup(field, levels, min(dates), max(dates) + dt.timedelta(days=1))


def apply_group(source: object, field: str, levels: tuple[str, ...]) -> None:
    """Append the level fields of ``field`` to a source snapshot (see ``Source``)."""
    src: Any = source
    if src.group is not None:
        raise UnsupportedPivotFeature("more than one grouped date field")
    column = src.columns[src.index(field)]
    if "d" not in src.kinds[src.index(field)]:
        raise PivotValidationError(f"group_dates needs a date field. {field!r} is not one.")
    group = make_group(field, levels, column)
    src.n_real = len(src.headers)
    for level, name in zip(levels, group.names(), strict=True):
        if name in src.headers:
            raise PivotValidationError(
                f"The source already has a field called {name!r}. Rename that column, because "
                "Excel names the grouped date levels that way."
            )
        src.headers.append(name)
        src.columns.append([group.label(level, d) for d in column])
        src.kinds.append(frozenset({"s"}))
        src.formats.append("General")
    src.group = group
