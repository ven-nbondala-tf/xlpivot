"""Decimal values, as Spark DECIMAL columns arrive through collect()."""

from decimal import Decimal

import openpyxl
import pytest

import xlpivot
from xlpivot.errors import PivotValidationError


class Row(tuple):
    """Stands in for a Spark Row: a tuple read by position, holding Decimal values."""


def book(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Region", "Revenue", "Code"])
    for r in rows:
        ws.append(list(r))
    wb.create_sheet("Summary")
    return wb


def grid(wb, **kw):
    kw.setdefault("name", "P")
    kw.setdefault("rows", ["Region"])
    kw.setdefault("values", {"Revenue": "sum"})
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], **kw)
    return {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }


def test_decimal_source_sums():
    wb = book(
        [("East", Decimal("10.25"), 1), ("East", Decimal("4.75"), 2), ("West", Decimal("5"), 3)]
    )
    cells = grid(wb)
    assert cells["B4"] == 15 and cells["B5"] == 5 and cells["B6"] == 20


def test_mixed_decimal_and_float():
    wb = book([("East", Decimal("1.5"), 1), ("East", 2.5, 2)])
    assert grid(wb)["B4"] == 4


def test_spark_row_pattern():
    rows = [
        Row(("East", Decimal("100.10"), Decimal("7"))),
        Row(("West", Decimal("50.40"), Decimal("8"))),
    ]
    wb = book([tuple(r) for r in rows])
    cells = grid(wb, values={"Revenue": "sum"})
    assert cells["B4"] == pytest.approx(100.1) and cells["B6"] == pytest.approx(150.5)


def test_decimal_axis_items_and_counts():
    wb = book([("East", Decimal("1"), Decimal("7")), ("West", Decimal("2"), Decimal("7.5"))])
    cells = grid(wb, rows=["Code"], values={"Revenue": "count"})
    assert cells["A4"] == 7 and cells["A5"] == 7.5


@pytest.mark.parametrize("bad", [Decimal("NaN"), Decimal("Infinity"), Decimal("-Infinity")])
def test_non_finite_decimal_refused(bad):
    wb = book([("East", bad, 1)])
    with pytest.raises(PivotValidationError, match="not a finite number"):
        grid(wb)


def test_decimal_too_large_refused():
    wb = book([("East", Decimal("1e400"), 1)])
    with pytest.raises(PivotValidationError):
        grid(wb)
