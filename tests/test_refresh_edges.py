"""Refresh on shapes it declines, and the helpers that look for formulas in a source."""

import io

import openpyxl
from openpyxl.worksheet.table import Table

from xlpivot.refresh import _formula_without_result, _holds_formula


def _book_with_formula_in_a_table():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["a", "b"])
    ws.append([1, "=A2*2"])
    ws.add_table(Table(displayName="T1", ref="A1:B2"))
    buffer = io.BytesIO()
    wb.save(buffer)
    return (
        openpyxl.load_workbook(io.BytesIO(buffer.getvalue())),
        openpyxl.load_workbook(io.BytesIO(buffer.getvalue()), data_only=True),
    )


def test_a_formula_without_a_saved_result_in_a_table_source_is_found():
    formulas, values = _book_with_formula_in_a_table()
    assert _formula_without_result(formulas, values, None, "T1") is True
    assert _formula_without_result(formulas, values, None, "NoSuchTable") is False


def test_a_cell_is_not_a_formula_when_no_formulas_were_loaded():
    assert _holds_formula(None, "Data", 1, 1) is False
