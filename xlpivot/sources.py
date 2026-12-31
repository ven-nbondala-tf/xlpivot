"""Read a CSV, parquet or Excel file into the rows xlpivot writes to a Data sheet.

CSV and Excel files need nothing beyond the standard library and openpyxl. Parquet needs the
``xlpivot[parquet]`` extra (pyarrow). Every reader stops as soon as it knows the file holds more
rows than an Excel sheet.
"""

from __future__ import annotations

import csv
import datetime as dt
import os
import re
from collections.abc import Sequence
from typing import Any

import openpyxl

from xlpivot.errors import PivotValidationError
from xlpivot.frame import EXCEL_MAX_ROWS, _is_date_column, check_heads, plain, too_many_rows

_ROW_HINT = "Filter or aggregate the file first, for example in Spark or with a query."
_NUMBER = re.compile(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?")
_INTEGER = re.compile(r"[+-]?\d+")
_LEADING_ZERO = re.compile(r"[+-]?0\d")  # an identifier such as 007, which must stay text
_DATE = re.compile(r"(\d{4})-(\d{2})-(\d{2})([ T](\d{2}):(\d{2})(:(\d{2}))?)?")
_TRUE, _FALSE = {"true"}, {"false"}


def read_file(
    path: str | os.PathLike[str],
    *,
    sheet: str | None = None,
    parse_dates: Sequence[str] = (),
) -> tuple[list[str], list[list[Any]], list[int]]:
    """Heads, rows and date-only columns of a .csv, .parquet or .xlsx file."""
    text = os.fspath(path)
    ext = os.path.splitext(text)[1].lower()
    if not os.path.exists(text):
        raise PivotValidationError(f"The source file {text!r} does not exist.")
    if ext != ".xlsx" and sheet is not None:
        raise PivotValidationError("--sheet applies to .xlsx files only.")
    if ext != ".csv" and parse_dates:
        raise PivotValidationError(
            "--parse-dates applies to .csv files only. Parquet and Excel files keep their dates."
        )
    if ext == ".csv":
        return _read_csv(text, parse_dates)
    if ext == ".parquet":
        return _read_parquet(text)
    if ext == ".xlsx":
        return _read_xlsx(text, sheet)
    raise PivotValidationError(
        f"The source {text!r} is not a .csv, .parquet or .xlsx file. "
        "Convert it first, or use xlpivot.from_dataframe."
    )


def _read_csv(
    path: str, parse_dates: Sequence[str]
) -> tuple[list[str], list[list[Any]], list[int]]:
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        try:
            heads = next(reader)
        except StopIteration:
            raise PivotValidationError(f"The file {path!r} is empty.") from None
        check_heads(heads, "file")
        missing = [d for d in parse_dates if d not in heads]
        if missing:
            raise PivotValidationError(
                f"--parse-dates names {missing[0]!r}, which is not a column. "
                f"Columns found: {', '.join(heads)}."
            )
        raw: list[list[str]] = []
        for line in reader:
            if not line:
                continue
            if len(raw) + 2 > EXCEL_MAX_ROWS:
                raise too_many_rows("more than that", _ROW_HINT)
            raw.append((line + [""] * len(heads))[: len(heads)])
    columns = [[line[k] for line in raw] for k in range(len(heads))]
    typed = [_type_column(heads[k], col, heads[k] in parse_dates) for k, col in enumerate(columns)]
    table = [[typed[k][i] for k in range(len(heads))] for i in range(len(raw))]
    date_only = [j for j in range(len(heads)) if _is_date_column([line[j] for line in table])]
    return heads, table, date_only


def _type_column(name: str, cells: list[str], as_date: bool) -> list[Any]:
    """Numbers, true/false and, when asked, dates. Anything else stays text, blanks stay empty."""
    found = [c.strip() for c in cells if c.strip() != ""]
    if as_date:
        return [_date(name, c.strip()) if c.strip() else None for c in cells]
    if found and all(_NUMBER.fullmatch(c) and not _LEADING_ZERO.match(c) for c in found):
        whole = all(_INTEGER.fullmatch(c) for c in found)
        return [(int(c) if whole else float(c)) if c.strip() else None for c in cells]
    if found and all(c.lower() in _TRUE | _FALSE for c in found):
        return [c.strip().lower() in _TRUE if c.strip() else None for c in cells]
    return [c if c != "" else None for c in cells]


def _date(name: str, text: str) -> dt.datetime:
    m = _DATE.fullmatch(text)
    if not m:
        raise PivotValidationError(
            f"Column {name!r} holds {text!r}, which is not a date such as 2026-01-31 or "
            "2026-01-31 14:30:00."
        )
    year, month, day = int(m[1]), int(m[2]), int(m[3])
    hour, minute, second = int(m[5] or 0), int(m[6] or 0), int(m[8] or 0)
    try:
        return dt.datetime(year, month, day, hour, minute, second)
    except ValueError:
        raise PivotValidationError(
            f"Column {name!r} holds {text!r}, which is not a real date."
        ) from None


def _read_parquet(path: str) -> tuple[list[str], list[list[Any]], list[int]]:
    try:
        import pyarrow.parquet as pq
    except ImportError:
        raise PivotValidationError(
            "Reading a parquet file needs pyarrow. Install it with: pip install 'xlpivot[parquet]'"
        ) from None
    meta = pq.ParquetFile(path).metadata
    heads = list(pq.ParquetFile(path).schema_arrow.names)
    check_heads(heads, "file")
    if meta.num_rows + 1 > EXCEL_MAX_ROWS:  # known from the footer, before any row is read
        raise too_many_rows(f"{meta.num_rows:,}", _ROW_HINT)
    columns = pq.read_table(path).to_pylist()
    table = [[plain(row[h], h) for h in heads] for row in columns]
    date_only = [j for j in range(len(heads)) if _is_date_column([line[j] for line in table])]
    return heads, table, date_only


def _read_xlsx(path: str, sheet: str | None) -> tuple[list[str], list[list[Any]], list[int]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet is None:
            ws = wb.worksheets[0]
        elif sheet in wb.sheetnames:
            ws = wb[sheet]
        else:
            raise PivotValidationError(
                f"The workbook has no sheet {sheet!r}. Sheets found: {', '.join(wb.sheetnames)}."
            )
        lines = ws.iter_rows(values_only=True)
        try:
            heads = [h for h in next(lines)]
        except StopIteration:
            raise PivotValidationError(f"The sheet {ws.title!r} is empty.") from None
        while heads and heads[-1] is None:
            heads.pop()  # trailing empty header cells
        check_heads(heads, "sheet")
        table: list[list[Any]] = []
        for line in lines:
            cells = list(line[: len(heads)])
            if all(c is None for c in cells):
                continue
            if len(table) + 2 > EXCEL_MAX_ROWS:
                raise too_many_rows("more than that", _ROW_HINT)
            cells += [None] * (len(heads) - len(cells))
            table.append([plain(v, heads[k]) for k, v in enumerate(cells)])
    finally:
        wb.close()
    date_only = [j for j in range(len(heads)) if _is_date_column([line[j] for line in table])]
    return heads, table, date_only
