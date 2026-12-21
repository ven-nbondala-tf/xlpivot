import io
import zipfile

import pytest
from helpers import as_table, blanks, workbook

import xlpivot

VALUES = {"Revenue": "sum"}


def _two_pivots():
    wb = workbook()
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], rows=["Region"], values=VALUES, name="P1")
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["E3"], rows=["Quarter"], values={"Units": "sum"}, name="P2"
    )
    return wb


def _filter_and_columns():
    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A5"],
        rows=["Region"],
        columns=["Quarter"],
        filters=["Channel"],
        values=VALUES,
        name="P1",
    )
    return wb


def _table():
    wb = workbook()
    as_table(wb)
    xlpivot.add(
        "SalesTable",
        target=wb["Summary"]["A3"],
        rows=["Region"],
        values={"Revenue": "sum", "Units": "sum"},
        name="P1",
    )
    return wb


def _blanks():
    wb = workbook(blanks())
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        rows=["Region"],
        columns=["Quarter"],
        values=VALUES,
        name="P1",
    )
    return wb


def _one(**kw):
    def build():
        wb = workbook(blanks() if kw.pop("blank_data", False) else None)
        xlpivot.add(wb["Data"], target=wb["Summary"][kw.pop("at", "A5")], name="P1", **kw)
        return wb

    return build


BUILDERS = {
    "two-rows": _one(rows=["Region", "Product"], values=VALUES),
    "two-rows-no-subtotals": _one(rows=["Region", "Product"], values=VALUES, subtotals=False),
    "two-columns": _one(rows=["Region"], columns=["Quarter", "Channel"], values=VALUES),
    "columns-two-values": _one(
        rows=["Region"], columns=["Quarter"], values={"Revenue": "sum", "Units": "sum"}
    ),
    "two-filters": _one(rows=["Region"], values=VALUES, filters=["Product", "Channel"], at="A6"),
    "two-pivots": _two_pivots,
    "filter-and-columns": _filter_and_columns,
    "table": _table,
    "blanks": _blanks,
}


@pytest.fixture(params=sorted(BUILDERS))
def built(request, tmp_path):
    """A saved workbook made by xlpivot, as (path, openpyxl workbook)."""
    wb = BUILDERS[request.param]()
    path = tmp_path / f"{request.param}.xlsx"
    wb.save(path)
    return path, wb


def read_zip(path):
    return zipfile.ZipFile(io.BytesIO(path.read_bytes()))
