"""Write a pandas or Spark DataFrame to a workbook and add a pivot table in one call."""

from __future__ import annotations

import datetime as dt
import decimal
import os
from collections.abc import Sequence
from typing import Any

import openpyxl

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
    frame : pandas.DataFrame or pyspark.sql.DataFrame
        The data. A Spark DataFrame is collected with ``toPandas`` and must fit in the driver's
        memory. Column names must be text and unique, with no multi-level columns. At most
        1,048,575 rows.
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
    if hasattr(frame, "toPandas"):
        frame = frame.toPandas()
    heads, table, date_only = _read_frame(frame)
    for label, sheet in (("data_sheet", data_sheet), ("pivot_sheet", pivot_sheet)):
        problem = _sheet_name_problem(sheet)
        if problem:
            raise PivotValidationError(f"{label} {sheet!r} {problem}")
    if data_sheet.casefold() == pivot_sheet.casefold():
        raise PivotValidationError("data_sheet and pivot_sheet must be different sheets.")
    wb = openpyxl.Workbook()
    data = wb.active
    assert data is not None
    data.title = data_sheet
    summary = wb.create_sheet(pivot_sheet)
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


def _read_frame(frame: Any) -> tuple[list[str], list[list[Any]], list[int]]:
    try:
        import pandas as pd
    except ImportError as why:  # pragma: no cover
        raise PivotValidationError("from_dataframe needs pandas to be installed.") from why
    if not isinstance(frame, pd.DataFrame):
        raise PivotValidationError(
            f"from_dataframe takes a pandas or Spark DataFrame, not {type(frame).__name__}."
        )
    if isinstance(frame.columns, pd.MultiIndex):
        raise PivotValidationError("The DataFrame has multi-level columns. Flatten them first.")
    heads = list(frame.columns)
    bad = [h for h in heads if not isinstance(h, str) or not h.strip()]
    if bad:
        raise PivotValidationError(
            f"Column names must be non-empty text. Found {bad[0]!r}. "
            "Use frame.columns = [str(c) for c in frame.columns]."
        )
    if len(set(heads)) != len(heads):
        raise PivotValidationError("The DataFrame has duplicate column names.")
    if not heads:
        raise PivotValidationError("The DataFrame has no columns.")
    if len(heads) > EXCEL_MAX_COLUMNS:
        raise PivotValidationError(f"Excel allows {EXCEL_MAX_COLUMNS} columns, found {len(heads)}.")
    if len(frame) + 1 > EXCEL_MAX_ROWS:
        raise PivotValidationError(
            f"Excel allows {EXCEL_MAX_ROWS - 1:,} data rows, found {len(frame):,}. "
            "Aggregate or filter the DataFrame first."
        )
    table: list[list[Any]] = []
    for line in frame.astype(object).itertuples(index=False, name=None):
        table.append([_cell(v, heads[k]) for k, v in enumerate(line)])
    date_only = [j for j in range(len(heads)) if _is_date_column([line[j] for line in table])]
    return heads, table, date_only


def _cell(v: Any, column: str) -> Any:
    import pandas as pd

    if v is None or v is pd.NaT or v is pd.NA:
        return None
    if isinstance(v, float) and v != v:
        return None
    if type(v).__name__ == "bool_":
        return bool(v)
    if isinstance(v, pd.Timestamp):
        v = v.tz_localize(None) if v.tzinfo is not None else v
        return v.to_pydatetime()
    if isinstance(v, dt.datetime):
        return v.replace(tzinfo=None)
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):
        return _cell(v.item(), column)
    if isinstance(v, (str, int, float, decimal.Decimal, dt.date)):
        return v
    raise PivotValidationError(
        f"Column {column!r} holds a value of type {type(v).__name__}, which Excel cannot show "
        "as a cell. Convert it to text or a number first."
    )


def _is_date_column(cells: list[Any]) -> bool:
    found = [c for c in cells if c is not None]
    return bool(found) and all(isinstance(c, dt.datetime) and c.time() == dt.time(0) for c in found)
