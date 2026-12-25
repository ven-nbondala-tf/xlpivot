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


V2 = [("Revenue", "sum"), ("Units", "sum")]
V4 = [("Revenue", "sum"), ("Revenue", "count"), ("Units", "sum"), ("Units", "average")]
NEW_SHAPES = {
    "three-rows": (["Region", "Quarter", "Product"], [], REV, {}),
    "three-rows-no-middle-subtotal": (
        ["Region", "Quarter", "Product"],
        [],
        REV,
        {"subtotals": {"Quarter": False}},
    ),
    "two-rows-column": (["Region", "Product"], ["Quarter"], REV, {}),
    "two-rows-two-values": (["Region", "Product"], [], V2, {}),
    "two-rows-column-two-values": (["Region", "Product"], ["Quarter"], V2, {}),
    "two-columns-two-values": (["Region"], ["Quarter", "Channel"], V2, {}),
    "three-rows-two-columns": (["Region", "Quarter"], ["Channel", "Product"], REV, {}),
    "four-values": (["Region"], ["Quarter"], V4, {}),
    "no-row-field": ([], ["Quarter"], REV, {}),
    "no-grand-totals": (
        ["Region", "Product"],
        ["Quarter"],
        REV,
        {"grand_total_row": False, "grand_total_column": False},
    ),
    "columns-no-subtotal": (["Region"], ["Quarter", "Channel"], REV, {"subtotals": False}),
}
LAYOUTS = {
    "compact": {},
    "outline": {"layout": "outline"},
    "tabular": {"layout": "tabular"},
    "classic": {"classic": True},
    "outline-bottom": {"layout": "outline", "subtotal_position": "bottom"},
    "tabular-repeat": {"layout": "tabular", "repeat_item_labels": True},
}


def _build(rows, cols, vals, opts, extra):
    from helpers import workbook

    import xlpivot

    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=rows,
        columns=cols,
        values=vals,
        **opts,
        **extra,
    )
    return wb


@pytest.mark.parametrize("layout", sorted(LAYOUTS))
@pytest.mark.parametrize("shape", sorted(NEW_SHAPES))
def test_libreoffice_numbers_for_new_shapes_and_layouts(shape, layout, tmp_path):
    from xlpivot.errors import UnsupportedPivotFeature

    rows, cols, vals, opts = NEW_SHAPES[shape]
    try:
        wb = _build(rows, cols, vals, opts, LAYOUTS[layout])
    except UnsupportedPivotFeature:
        pytest.skip("xlpivot refuses this combination")
    path = tmp_path / "x.xlsx"
    wb.save(path)
    found = list(csv.reader(convert(path, tmp_path).open(newline="")))
    want = pivot_numbers(BASE, rows, cols, vals, **opts)
    assert sorted(numbers(found)) == pytest.approx(sorted(want))


@pytest.mark.parametrize(
    ("rows", "columns", "options"),
    [
        (["Region"], [], {}),
        (["Region", "Product"], ["Quarter"], {}),
        (["Region", "Product"], [], {"layout": "tabular"}),
    ],
)
def test_libreoffice_agrees_with_a_refreshed_pivot_of_a_grown_source(
    rows, columns, options, tmp_path
):
    """After refresh, the stored cells and LibreOffice's own pivot both equal pandas."""
    import openpyxl
    from helpers import BASE, workbook

    import xlpivot

    new = [["Overseas", "Q1", "Online", "Widget", 55, 5], ["East", "Q3", "Store", "Cog", 12, 2]]
    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=rows,
        columns=columns,
        values=REV,
        **options,
    )
    path = tmp_path / "grown.xlsx"
    wb.save(path)
    grown = openpyxl.load_workbook(path)
    for row in new:
        grown["Data"].append(row)
    grown.save(path)
    assert xlpivot.refresh(path).ok
    want = pivot_numbers([*BASE, *new], rows, columns, REV)
    stored = openpyxl.load_workbook(path)["Summary"]
    cells = [
        c.value for line in stored.iter_rows() for c in line if isinstance(c.value, (int, float))
    ]
    assert sorted(cells) == pytest.approx(sorted(want))
    out = list(csv.reader(convert(path, tmp_path).open(newline="")))
    assert sorted(numbers(out)) == pytest.approx(sorted(want))
