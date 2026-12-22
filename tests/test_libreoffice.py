"""LibreOffice opens each file headless and rebuilds the pivots. Its CSV numbers must agree."""

import csv
import shutil
import subprocess

import pytest
from conftest import BUILDERS
from helpers import BASE, blanks, pivot_numbers

SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")
pytest.importorskip("pandas")
pytestmark = pytest.mark.skipif(SOFFICE is None, reason="LibreOffice is not installed.")

FILTER = "csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1"


def convert(path, outdir):
    subprocess.run(
        [
            SOFFICE,
            "--headless",
            f"-env:UserInstallation=file://{outdir}/profile",
            "--convert-to",
            FILTER,
            "--outdir",
            str(outdir),
            str(path),
        ],
        check=True,
        capture_output=True,
        timeout=180,
    )
    return outdir / f"{path.stem}-Summary.csv"


def numbers(rows):
    out = []
    for row in rows:
        for cell in row:
            try:
                out.append(float(cell))
            except ValueError:
                pass
    return out


REV = [("Revenue", "sum")]
# What each builder in conftest makes, as (data, pivots), with every pivot as
# (rows, columns, values, options). The numbers come from pandas, not from xlpivot.
EXPECTED = {
    "two-pivots": (None, [(["Region"], [], REV, {}), (["Quarter"], [], [("Units", "sum")], {})]),
    "filter-and-columns": (None, [(["Region"], ["Quarter"], REV, {})]),
    "table": (None, [(["Region"], [], [("Revenue", "sum"), ("Units", "sum")], {})]),
    "blanks": ("blanks", [(["Region"], ["Quarter"], REV, {})]),
    "two-rows": (None, [(["Region", "Product"], [], REV, {})]),
    "two-rows-no-subtotals": (None, [(["Region", "Product"], [], REV, {"subtotals": False})]),
    "two-columns": (None, [(["Region"], ["Quarter", "Channel"], REV, {})]),
    "columns-two-values": (
        None,
        [(["Region"], ["Quarter"], [("Revenue", "sum"), ("Units", "sum")], {})],
    ),
    "two-filters": (None, [(["Region"], [], REV, {})]),
}


def expected_numbers(name):
    data, pivots = EXPECTED[name]
    rows = blanks() if data == "blanks" else BASE
    found = []
    for r, c, v, kw in pivots:
        found += pivot_numbers(rows, r, c, v, **kw)
    return sorted(found)


@pytest.mark.parametrize("name", sorted(BUILDERS))
def test_libreoffice_rebuilds_the_expected_numbers(name, tmp_path):
    """LibreOffice recalculates each pivot from the source. Its numbers equal pandas' numbers."""
    path = tmp_path / f"{name}.xlsx"
    BUILDERS[name]().save(path)
    rows = list(csv.reader(convert(path, tmp_path).open(newline="")))
    assert sorted(numbers(rows)) == pytest.approx(expected_numbers(name))


def test_libreoffice_recalculates_instead_of_reading_the_cells(tmp_path):
    """Tamper with two stored cells. LibreOffice still gives the true numbers."""
    wb = BUILDERS["two-rows"]()
    ws = wb["Summary"]
    ws["B6"].value = 999
    ws["B9"].value = 9999
    path = tmp_path / "tampered.xlsx"
    wb.save(path)
    rows = list(csv.reader(convert(path, tmp_path).open(newline="")))
    got = sorted(numbers(rows))
    assert got == pytest.approx(expected_numbers("two-rows"))
    assert 999 not in got and 9999 not in got


def test_libreoffice_groups_text_that_differs_in_case_like_xlpivot(tmp_path):
    from helpers import workbook

    import xlpivot

    wb = workbook()
    wb["Data"]["A3"].value = "east"
    wb["Data"]["A4"].value = "EAST"
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], rows=["Region"], values={"Revenue": "sum"}, name="P"
    )
    path = tmp_path / "case.xlsx"
    wb.save(path)
    rows = list(csv.reader(convert(path, tmp_path).open(newline="")))
    assert sorted(numbers(rows)) == [400, 570, 800, 1770]
