"""Read the source range of a pivot into plain Python values, and refuse what we cannot cache."""

from __future__ import annotations

import datetime as dt
import decimal
import math
import re
from dataclasses import dataclass, field
from typing import Any

from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

MAX_TEXT = 255


@dataclass
class Source:
    """The cached copy of a source range. One per pivot cache."""

    sheet: str
    ref: str | None
    table: str | None
    bounds: tuple[int, int, int, int]  # min_col, min_row, max_col, max_row of the whole range
    headers: list[str]
    columns: list[list[Any]]  # values: str, int, float, datetime or None
    kinds: list[frozenset[str]] = field(
        default_factory=list
    )  # of "s", "n", "d", "l" (true/false), "b" (blank)
    formats: list[str] = field(default_factory=list)  # number format of each column
    numfmt_ids: list[int] = field(default_factory=list)  # style id of each column's format
    group: Any = None  # a DateGroup: its level fields follow the real ones in headers
    n_real: int = -1  # how many headers are source columns, the rest are date group levels

    @property
    def key(self) -> tuple[str, str]:
        return (self.sheet, self.table or self.ref or "")

    @property
    def real_count(self) -> int:
        return len(self.headers) if self.n_real < 0 else self.n_real

    def group_level(self, name: str) -> str | None:
        """The level (years, quarters, months) a field name stands for, or None."""
        return None if self.group is None else self.group.level_of(name)

    @property
    def n_records(self) -> int:
        return len(self.columns[0]) if self.columns else 0

    def index(self, name: str) -> int:
        try:
            return self.headers.index(name)
        except ValueError:
            have = ", ".join(self.headers)
            raise PivotValidationError(
                f"The source has no field {name!r}. Fields found: {have}."
            ) from None

    def covers(self, sheet: str, min_col: int, min_row: int, max_col: int, max_row: int) -> bool:
        """True if the box overlaps the source range on the same sheet."""
        c0, r0, c1, r1 = self.bounds
        return sheet == self.sheet and not (
            max_col < c0 or min_col > c1 or max_row < r0 or min_row > r1
        )


def _ref(bounds: tuple[int, int, int, int]) -> str:
    c0, r0, c1, r1 = bounds
    return f"{get_column_letter(c0)}{r0}:{get_column_letter(c1)}{r1}"


def _find_table(wb: Workbook, name: str) -> tuple[Worksheet, Any]:
    for ws in wb.worksheets:
        if name in ws.tables:
            return ws, ws.tables[name]
    raise PivotValidationError(f"The workbook has no sheet range or table named {name!r}.")


def _locate(source: Any, wb: Workbook) -> tuple[Worksheet, tuple[int, int, int, int], str | None]:
    """Return the worksheet, the range (min_col, min_row, max_col, max_row) and a table name."""
    if isinstance(source, Worksheet):
        if source.max_row < 2 or source.max_column < 1:
            raise PivotValidationError(f"Sheet {source.title!r} has no data rows to summarise.")
        return source, _trimmed(source), None
    if isinstance(source, tuple) and len(source) == 2 and isinstance(source[0], Worksheet):
        ws, rng = source
        return ws, _bounds(rng), None
    if isinstance(source, str):
        if "!" in source:
            sheet, rng = source.rsplit("!", 1)
            sheet = sheet.strip("'").replace("''", "'")
            if sheet not in wb.sheetnames:
                raise PivotValidationError(f"The workbook has no sheet named {sheet!r}.")
            return wb[sheet], _bounds(rng), None
        ws, table = _find_table(wb, source)
        c0, r0, c1, r1 = range_boundaries(table.ref)
        if getattr(table, "headerRowCount", 1) == 0:
            raise UnsupportedPivotFeature("a table without a header row")
        r1 -= getattr(table, "totalsRowCount", None) or 0
        return ws, (c0, r0, c1, r1), table.name
    raise PivotValidationError(
        "The source must be a worksheet, a (worksheet, 'A1:F13') pair, 'Sheet!A1:F13', "
        "or the name of an Excel table."
    )


def _trimmed(ws: Worksheet) -> tuple[int, int, int, int]:
    """The used range without trailing rows and columns that hold no value.

    Formatting alone can extend the used range. Excel's Insert PivotTable ignores it too.
    Only the cells that already exist are looked at, so the worksheet is not changed.
    """
    c0, r0, c1, r1 = ws.min_column, ws.min_row, ws.max_column, ws.max_row
    held = [(r, c) for (r, c), cell in ws._cells.items() if cell.value not in (None, "")]
    if not held:
        return c0, r0, c1, r1
    last_row = max(r for r, _ in held)
    last_col = max(c for _, c in held)
    return c0, r0, min(c1, max(last_col, c0)), min(r1, max(last_row, r0 + 1))


def _bounds(rng: str) -> tuple[int, int, int, int]:
    clean = rng.replace("$", "")
    if not re.fullmatch(r"[A-Za-z]{1,3}\d+:[A-Za-z]{1,3}\d+", clean):
        raise PivotValidationError(f"{rng!r} is not a range like 'A1:F13'.")
    c0, r0, c1, r1 = range_boundaries(clean.upper())
    return c0, r0, c1, r1


def read_source(source: Any, wb: Workbook) -> Source:
    """Read the source range. Raises a clear error for anything the cache cannot hold."""
    ws, bounds, table = _locate(source, wb)
    c0, r0, c1, r1 = bounds
    if r1 <= r0:
        raise PivotValidationError("The source needs a header row and at least one data row.")

    headers: list[str] = []
    for col in range(c0, c1 + 1):
        cell = ws.cell(r0, col)
        head = cell.value
        where = f"{get_column_letter(col)}{r0}"
        if not isinstance(head, str) or not head.strip():
            raise PivotValidationError(f"The header in {where} must be text. Found {head!r}.")
        if cell.data_type == "f":
            raise PivotValidationError(
                f"The header in {where} is a formula. Write the header as text first."
            )
        if len(head) > MAX_TEXT:
            raise PivotValidationError(
                f"The header in {where} is longer than {MAX_TEXT} characters."
            )
        headers.append(head)
    lowered = [h.casefold() for h in headers]
    dupes = sorted({h for h, low in zip(headers, lowered, strict=True) if lowered.count(low) > 1})
    if dupes:
        raise PivotValidationError(f"Two headers are the same: {', '.join(dupes)}.")

    columns: list[list[Any]] = [[] for _ in headers]
    for row in range(r0 + 1, r1 + 1):
        values = []
        for i, col in enumerate(range(c0, c1 + 1)):
            values.append(_cell_value(ws.cell(row, col), headers[i]))
        if all(v is None for v in values):
            raise PivotValidationError(
                f"Row {row} of the source is empty. Remove it, or pass the exact range."
            )
        for i, v in enumerate(values):
            columns[i].append(v)

    for column in columns:
        _merge_case(column)

    out = Source(
        sheet=ws.title,
        ref=None if table else _ref(bounds),
        table=table,
        bounds=bounds,
        headers=headers,
        columns=columns,
    )
    out.kinds = [_kinds(c, h) for c, h in zip(columns, headers, strict=True)]
    for i, col in enumerate(range(c0, c1 + 1)):
        first = next((r for r, v in enumerate(columns[i]) if v is not None), None)
        fmt = ws.cell(r0 + 1 + first, col).number_format if first is not None else "General"
        out.formats.append(fmt)
    return out


def _merge_case(column: list[Any]) -> None:
    """Text that differs only in case is one item in Excel. Keep the first spelling seen."""
    first: dict[str, str] = {}
    for i, v in enumerate(column):
        if isinstance(v, str):
            column[i] = first.setdefault(v.lower(), v)


_LEAVE_OUT = (
    "If the pivot does not use this column, pass an explicit range or an Excel table "
    "that leaves the column out."
)


def _cell_value(cell: Any, header: str) -> Any:
    where = f"{cell.coordinate} (field {header!r})"
    value = cell.value
    if cell.data_type == "f":
        raise UnsupportedPivotFeature(
            f"formulas in the source ({where})",
            "Write the values into the source first, because xlpivot cannot calculate formulas. "
            + _LEAVE_OUT,
            permanent=True,
        )
    if cell.data_type == "e":
        raise UnsupportedPivotFeature(
            f"error values in the source ({where})", _LEAVE_OUT, permanent=True
        )
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, decimal.Decimal):
        # Excel stores doubles, so a Decimal keeps about 15 significant digits.
        if not value.is_finite():
            raise PivotValidationError(f"{where} holds a value that is not a finite number.")
        number = float(value)
        if not math.isfinite(number):
            raise PivotValidationError(f"{where} holds a number too large for Excel.")
        return int(number) if number.is_integer() and abs(number) < 1e15 else number
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            raise PivotValidationError(f"{where} holds a value that is not a finite number.")
        return value
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return dt.datetime(value.year, value.month, value.day)
    if isinstance(value, (dt.time, dt.timedelta)):
        raise UnsupportedPivotFeature(
            f"time or duration values in the source ({where})", _LEAVE_OUT
        )
    if isinstance(value, str):
        if len(value) > MAX_TEXT:
            raise UnsupportedPivotFeature(
                f"text longer than {MAX_TEXT} characters in the source ({where})",
                _LEAVE_OUT,
                permanent=True,
            )
        if any(ord(ch) < 32 and ch not in "\t\n\r" for ch in value):
            raise PivotValidationError(f"{where} holds a control character that XML cannot store.")
        return value
    raise UnsupportedPivotFeature(f"{type(value).__name__} values in the source ({where})")


def _kinds(column: list[Any], header: str) -> frozenset[str]:
    kinds: set[str] = set()
    for v in column:
        if v is None:
            kinds.add("b")
        elif isinstance(v, bool):
            kinds.add("l")
        elif isinstance(v, str):
            kinds.add("s")
        elif isinstance(v, dt.datetime):
            kinds.add("d")
        else:
            kinds.add("n")
    if "d" in kinds and kinds - {"d", "b"}:
        raise UnsupportedPivotFeature(
            f"dates mixed with other values in one column ({header!r})",
            "Keep one kind of value in each column.",
            permanent=True,
        )
    if "l" in kinds and kinds - {"l", "b"}:
        raise UnsupportedPivotFeature(
            f"true/false values mixed with other values in one column ({header!r})",
            "Keep one kind of value in each column.",
            permanent=True,
        )
    return frozenset(kinds)


def rows_with_data(sheet: Any, first_col: int, last_col: int, after_row: int) -> set[int]:
    """The rows below ``after_row`` that hold a value in the given columns.

    The cost follows the cells that exist, not the size of the area, so a file that names a huge
    range costs no more than its real content.
    """
    return {
        r
        for (r, c), cell in sheet._cells.items()
        if r > after_row and first_col <= c <= last_col and cell.value is not None
    }
