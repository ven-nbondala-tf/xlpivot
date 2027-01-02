"""Write a pandas, Polars or Spark DataFrame (or rows from a file) to a workbook and add a pivot.

`from_dataframe` and `from_spark` are public. Every other function here is internal and may change
in any release. For several pivots from DataFrames use `xlpivot.build_report` with
`{'frame': df}` sources.
"""

from __future__ import annotations

import datetime as dt
import decimal
import os
import sys
from collections.abc import Sequence
from typing import Any

import openpyxl

from xlpivot import autofit as fit
from xlpivot.api import PivotInfo, add, save_to
from xlpivot.errors import PivotValidationError

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
_DATE_ONLY = "yyyy-mm-dd"


def _sheet_name_problem(name: Any) -> str | None:
    """Why Excel would not open a workbook with this sheet name, or None."""
    if not isinstance(name, str) or not name:
        return "must be non-empty text."
    if len(name) > 31:
        return "is longer than 31 characters, which Excel does not allow."
    bad = sorted({ch for ch in name if ch in "[]:*?/\\"})
    if bad:
        return f"holds {' '.join(bad)}, which Excel does not allow in a sheet name."
    if name.startswith("'") or name.endswith("'"):
        return "starts or ends with an apostrophe, which Excel does not allow."
    if name.casefold() == "history":
        return "is a name Excel keeps for itself."
    return None


def from_dataframe(
    frame: Any,
    path: str | os.PathLike[str],
    *,
    values: Any,
    rows: Sequence[str] = (),
    columns: Sequence[str] = (),
    filters: Sequence[str] = (),
    name: str = "Pivot",
    data_sheet: str = "Data",
    pivot_sheet: str = "Summary",
    target: str | None = None,
    **options: Any,
) -> PivotInfo:
    """Write a DataFrame to a ``Data`` sheet, add one pivot on a ``Summary`` sheet and save.

    Dates with no time of day get the format ``yyyy-mm-dd``. Booleans stay true/false cells,
    missing values become empty cells and ``Decimal`` values become numbers. The file is saved
    through a temporary local file, so ``path`` can be a Unity Catalog volume.

    Parameters
    ----------
    frame : pandas.DataFrame, polars.DataFrame or pyspark.sql.DataFrame
        The data. A Spark DataFrame is counted first and then collected on the driver, so it must
        fit in the driver's memory. Column names must be text and unique, with no multi-level
        columns. At most 1,048,575 rows.
    path : str or os.PathLike
        The .xlsx file to write.
    values : dict or sequence
        The value fields, as in ``xlpivot.add``.
    rows : sequence of str, default ()
        Row fields, as in ``xlpivot.add``.
    columns : sequence of str, default ()
        Column fields, as in ``xlpivot.add``.
    filters : sequence of str, default ()
        Filter fields, as in ``xlpivot.add``.
    name : str, default "Pivot"
        The pivot table's name.
    data_sheet : str, default "Data"
        The name of the sheet that holds the data.
    pivot_sheet : str, default "Summary"
        The name of the sheet that holds the pivot. It must differ from ``data_sheet``.
    target : str or None, default None
        The pivot's top-left cell on ``pivot_sheet``, such as ``"B4"``. ``None`` means ``A3``,
        one row lower for each filter after the first.
    **options
        Any other option of ``xlpivot.add``, such as ``layout`` or ``grand_total_row``.

    Returns
    -------
    PivotInfo
        ``name``, ``sheet`` and ``location`` of the pivot.

    Raises
    ------
    PivotValidationError
        The data or the request is wrong: duplicate column names, too many rows, a bad sheet
        name or a bad option.
    UnsupportedPivotFeature
        The request is valid Excel but xlpivot does not write it yet.

    Examples
    --------
    >>> xlpivot.from_dataframe(
    ...     df, "report.xlsx", rows=["Region"], values={"Revenue": "sum"}
    ... )  # doctest: +SKIP
    PivotInfo(name='Pivot', sheet='Summary', location='A3:B8')
    """
    heads, table, date_only = read_any_frame(frame)
    return write_pivot_workbook(
        heads,
        table,
        date_only,
        path,
        values=values,
        rows=rows,
        columns=columns,
        filters=filters,
        name=name,
        data_sheet=data_sheet,
        pivot_sheet=pivot_sheet,
        target=target,
        **options,
    )


def from_spark(
    frame: Any,
    path: str | os.PathLike[str],
    *,
    values: Any,
    rows: Sequence[str] = (),
    columns: Sequence[str] = (),
    filters: Sequence[str] = (),
    name: str = "Pivot",
    data_sheet: str = "Data",
    pivot_sheet: str = "Summary",
    target: str | None = None,
    **options: Any,
) -> PivotInfo:
    """Write a Spark DataFrame to a ``Data`` sheet, add one pivot and save, for example to a volume.

    The table is counted before it is collected. A table with more rows than Excel holds is
    refused, so a large table never reaches the driver. ``Decimal`` columns stay exact until
    xlpivot writes them as numbers, and dates and timestamps keep their types. The file is saved
    through a temporary local file, so ``path`` can be a Unity Catalog volume.

    Parameters
    ----------
    frame : pyspark.sql.DataFrame
        The data. It is collected on the driver and must fit in its memory. Column names must
        be text and unique. At most 1,048,575 rows.
    path : str or os.PathLike
        The .xlsx file to write, for example ``/Volumes/<catalog>/<schema>/<volume>/report.xlsx``.
    values : dict or sequence
        The value fields, as in ``xlpivot.add``.
    rows : sequence of str, default ()
        Row fields, as in ``xlpivot.add``.
    columns : sequence of str, default ()
        Column fields, as in ``xlpivot.add``.
    filters : sequence of str, default ()
        Filter fields, as in ``xlpivot.add``.
    name : str, default "Pivot"
        The pivot table's name.
    data_sheet : str, default "Data"
        The name of the sheet that holds the data.
    pivot_sheet : str, default "Summary"
        The name of the sheet that holds the pivot. It must differ from ``data_sheet``.
    target : str or None, default None
        The pivot's top-left cell on ``pivot_sheet``. ``None`` means ``A3``, one row lower for
        each filter after the first.
    **options
        Any other option of ``xlpivot.add``.

    Returns
    -------
    PivotInfo
        ``name``, ``sheet`` and ``location`` of the pivot.

    Raises
    ------
    PivotValidationError
        The table has more rows than Excel holds, the column names are wrong, or the request
        is wrong.
    UnsupportedPivotFeature
        The request is valid Excel but xlpivot does not write it yet.

    Examples
    --------
    >>> xlpivot.from_spark(
    ...     spark.table("main.sales.orders"),
    ...     "/Volumes/main/sales/reports/orders.xlsx",
    ...     rows=["region"],
    ...     values={"revenue": "sum"},
    ... )  # doctest: +SKIP
    PivotInfo(name='Pivot', sheet='Summary', location='A3:B8')
    """
    if type(frame).__module__.split(".")[0] != "pyspark" and not hasattr(frame, "toPandas"):
        raise PivotValidationError(
            f"from_spark takes a Spark DataFrame, not {type(frame).__name__}. "
            "Use from_dataframe for pandas or Polars."
        )
    return from_dataframe(
        frame,
        path,
        values=values,
        rows=rows,
        columns=columns,
        filters=filters,
        name=name,
        data_sheet=data_sheet,
        pivot_sheet=pivot_sheet,
        target=target,
        **options,
    )


def fill_data_sheet(
    data: Any,
    heads: list[str],
    table: list[list[Any]],
    date_only: list[int],
    autofit: bool = True,
) -> None:
    """Internal: may change in any release. For several pivots from DataFrames use
    ``xlpivot.build_report`` with ``{'frame': df}`` sources.

    Write the header and rows to a worksheet. Text stays text and date-only columns say so.
    """
    data.append(heads)
    for line in table:
        data.append(line)
    for sheet_row in data.iter_rows():
        for cell in sheet_row:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # text that starts with "=" must stay text
    for j in date_only:
        for i in range(2, len(table) + 2):
            data.cell(i, j + 1).number_format = _DATE_ONLY
    if autofit:
        data.freeze_panes = "A2"
        formats = {j: _DATE_ONLY for j in date_only}
        widths = fit.fit_data_columns(heads, table, formats)
        fit.widen(data, {j + 1: w for j, w in enumerate(widths)})


def write_pivot_workbook(
    heads: list[str],
    table: list[list[Any]],
    date_only: list[int],
    path: str | os.PathLike[str],
    *,
    values: Any,
    rows: Sequence[str] = (),
    columns: Sequence[str] = (),
    filters: Sequence[str] = (),
    name: str = "Pivot",
    data_sheet: str = "Data",
    pivot_sheet: str = "Summary",
    target: str | None = None,
    **options: Any,
) -> PivotInfo:
    """Internal: may change in any release. For several pivots from DataFrames use
    ``xlpivot.build_report`` with ``{'frame': df}`` sources.

    Write the table to a Data sheet, add one pivot, and save. Shared by every entry point.
    """
    for label, sheet in (("data_sheet", data_sheet), ("pivot_sheet", pivot_sheet)):
        problem = _sheet_name_problem(sheet)
        if problem:
            raise PivotValidationError(f"{label} {sheet!r} {problem}")
    if data_sheet.casefold() == pivot_sheet.casefold():
        raise PivotValidationError("data_sheet and pivot_sheet must be different sheets.")
    last = max((i for i, line in enumerate(table) if any(v is not None for v in line)), default=-1)
    for i, line in enumerate(table[: last + 1]):
        if all(v is None for v in line):
            raise PivotValidationError(
                f"Row {i + 1} of the data has no value in any column. Drop such rows first: "
                "df.dropna(how='all') in pandas or Polars, WHERE NOT (all columns IS NULL) in "
                "Spark, or delete them from the file."
            )
    wb = openpyxl.Workbook()
    data = wb.active
    assert data is not None
    data.title = data_sheet
    summary = wb.create_sheet(pivot_sheet)
    autofit = bool(options.get("autofit", True))
    fill_data_sheet(data, heads, table, date_only, autofit)
    info = add(
        data,
        target=summary[target or f"A{3 + max(0, len(filters) - 1)}"],
        name=name,
        rows=rows,
        columns=columns,
        values=values,
        filters=filters,
        **options,
    )
    save_to(wb, path)
    return info


def check_heads(heads: list[Any], what: str = "DataFrame") -> None:
    """Internal: may change in any release. For several pivots from DataFrames use
    ``xlpivot.build_report`` with ``{'frame': df}`` sources.

    Refuse column names Excel or a pivot cannot use.
    """
    bad = [h for h in heads if not isinstance(h, str) or not h.strip()]
    if bad:
        raise PivotValidationError(
            f"Column names must be non-empty text. Found {bad[0]!r}. "
            "Use frame.columns = [str(c) for c in frame.columns]."
        )
    if len(set(heads)) != len(heads):
        raise PivotValidationError(f"The {what} has duplicate column names.")
    if not heads:
        raise PivotValidationError(f"The {what} has no columns.")
    if len(heads) > EXCEL_MAX_COLUMNS:
        raise PivotValidationError(f"Excel allows {EXCEL_MAX_COLUMNS} columns, found {len(heads)}.")


def too_many_rows(found: str, hint: str) -> PivotValidationError:
    """Internal: may change in any release. For several pivots from DataFrames use
    ``xlpivot.build_report`` with ``{'frame': df}`` sources.

    The error for a source with more rows than Excel allows.
    """
    return PivotValidationError(
        f"Excel allows {EXCEL_MAX_ROWS - 1:,} data rows, found {found}. {hint}"
    )


def read_any_frame(frame: Any) -> tuple[list[str], list[list[Any]], list[int]]:
    """Internal: may change in any release. For several pivots from DataFrames use
    ``xlpivot.build_report`` with ``{'frame': df}`` sources.

    Heads, rows and the date-only columns of a pandas, Polars or Spark DataFrame.
    """
    kind = type(frame).__module__.split(".")[0]
    if kind == "pyspark":
        return _read_spark(frame)
    if kind == "polars":
        return _read_polars(frame)
    if kind != "pandas" and hasattr(frame, "toPandas"):  # another Spark-like frame
        return _read_frame(frame.toPandas())
    return _read_frame(frame)


def _finish(
    heads: list[str], lines: Any, column: Any = None
) -> tuple[list[str], list[list[Any]], list[int]]:
    table = [[plain(v, heads[k]) for k, v in enumerate(line)] for line in lines]
    date_only = [j for j in range(len(heads)) if _is_date_column([line[j] for line in table])]
    return heads, table, date_only


def _read_spark(frame: Any) -> tuple[list[str], list[list[Any]], list[int]]:
    heads = list(frame.columns)
    check_heads(heads, "Spark DataFrame")
    # Count at most one row more than Excel holds, so a huge table is never collected.
    if frame.limit(EXCEL_MAX_ROWS).count() + 1 > EXCEL_MAX_ROWS:
        raise too_many_rows(
            "more than that",
            "Filter or pre-aggregate the table in Spark first, for example with a WHERE clause "
            "or a GROUP BY, so that fewer rows reach the pivot.",
        )
    return _finish(heads, (tuple(row) for row in frame.collect()))


def _read_polars(frame: Any) -> tuple[list[str], list[list[Any]], list[int]]:
    heads = list(frame.columns)
    check_heads(heads, "Polars DataFrame")
    if frame.height + 1 > EXCEL_MAX_ROWS:
        raise too_many_rows(f"{frame.height:,}", "Filter or aggregate the DataFrame first.")
    return _finish(heads, frame.rows())


def _read_frame(frame: Any) -> tuple[list[str], list[list[Any]], list[int]]:
    try:
        import pandas as pd
    except ImportError as why:  # pragma: no cover
        raise PivotValidationError("from_dataframe needs pandas to be installed.") from why
    if not isinstance(frame, pd.DataFrame):
        raise PivotValidationError(
            f"from_dataframe takes a pandas, Polars or Spark DataFrame, not {type(frame).__name__}."
        )
    if isinstance(frame.columns, pd.MultiIndex):
        raise PivotValidationError("The DataFrame has multi-level columns. Flatten them first.")
    heads = list(frame.columns)
    check_heads(heads)
    if len(frame) + 1 > EXCEL_MAX_ROWS:
        raise too_many_rows(f"{len(frame):,}", "Aggregate or filter the DataFrame first.")
    return _finish(heads, frame.astype(object).itertuples(index=False, name=None))


def plain(v: Any, column: str) -> Any:
    """Internal: may change in any release. For several pivots from DataFrames use
    ``xlpivot.build_report`` with ``{'frame': df}`` sources.

    One cell value as a plain Python value openpyxl can write.
    """
    if v is None:
        return None
    pandas = sys.modules.get("pandas")
    if pandas is not None and (v is pandas.NaT or v is pandas.NA):
        return None
    if isinstance(v, float) and v != v:
        return None
    if type(v).__name__ == "bool_":
        return bool(v)
    if hasattr(v, "to_pydatetime"):  # a pandas Timestamp
        v = v.to_pydatetime()
    if isinstance(v, dt.datetime):
        return v.replace(tzinfo=None)
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):
        return plain(v.item(), column)
    if isinstance(v, (str, int, float, decimal.Decimal, dt.date)):
        return v
    raise PivotValidationError(
        f"Column {column!r} holds a value of type {type(v).__name__}, which Excel cannot show "
        "as a cell. Convert it to text or a number first."
    )


def _is_date_column(cells: list[Any]) -> bool:
    found = [c for c in cells if c is not None]
    return bool(found) and all(isinstance(c, dt.datetime) and c.time() == dt.time(0) for c in found)
