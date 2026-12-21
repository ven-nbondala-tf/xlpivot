"""The public functions: ``add`` queues a pivot on a workbook, ``save`` writes the file."""

from __future__ import annotations

import os
from collections.abc import Mapping, Sequence
from typing import Any

from xlpivot.model import PivotSpec, build_spec

_NOT_READY = "Writing pivots is not implemented yet. This is the project scaffold."


def add(
    source: Any,
    *,
    target: Any,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Mapping[str, str],
    filters: Sequence[str] = (),
    name: str,
    row_grand_totals: bool = True,
    column_grand_totals: bool = True,
    subtotals: bool = True,
) -> PivotSpec:
    """Add a pivot table to a workbook.

    ``source`` is a worksheet (its used range) or an Excel table name. ``target`` is the
    top-left cell of the pivot. The request is checked first, so a wrong request fails before
    anything is written.
    """
    build_spec(
        name=name,
        rows=rows,
        columns=columns,
        values=values,
        filters=filters,
        row_grand_totals=row_grand_totals,
        column_grand_totals=column_grand_totals,
        subtotals=subtotals,
    )
    raise NotImplementedError(_NOT_READY)


def save(workbook: Any, path: str | os.PathLike[str]) -> None:
    """Save the workbook with its pivots to ``path``."""
    raise NotImplementedError(_NOT_READY)
