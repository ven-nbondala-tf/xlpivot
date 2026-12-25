"""Groups with no numbers, compared with pivots Excel for Mac built over the same data.

Excel built each pivot over the usual test data with some Revenue cells cleared, so that a whole
group had no numbers. For every aggregation the group's cell is empty, and the subtotals and
grand totals come from the other groups. The cases with every Revenue cell cleared compare the
first value column only, because Excel also adds a second value field in that case.
"""

import io
import json
import pathlib
import re
import zipfile

import openpyxl
import pytest
from helpers import BASE, workbook

import xlpivot

REF = json.loads((pathlib.Path(__file__).parent / "golden/blanks/excel_blanks.json").read_text())
HOWS = ("sum", "count", "average", "min", "max")
TAGS = ("location", "rowFields", "rowItems", "colFields", "colItems", "dataFields")
SHAPES = {
    "rows": (range(4, 8), dict(rows=["Region"])),
    "cross": (range(4, 6), dict(rows=["Region"], columns=["Quarter"])),
    "tworows": (range(5, 7), dict(rows=["Region", "Product"])),
    "allblank": (range(12), dict(rows=["Region"])),
}
CASES = [f"n_{how}_{shape}" for how in HOWS for shape in SHAPES]


def build(case):
    _, how, shape = case.split("_")
    cleared, options = SHAPES[shape]
    rows = [list(r) for r in BASE]
    for i in cleared:
        rows[i][4] = None
    wb = workbook(rows)
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1",
        values={"Revenue": how}, **options,
    )  # fmt: skip
    return wb


@pytest.mark.parametrize("case", CASES)
def test_blank_groups_match_excel(case):
    wb = build(case)
    first_column_only = case.endswith("allblank")
    got = {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }
    want = REF[case]["cells"]
    if first_column_only:
        want = {k: v for k, v in want.items() if k[0] in "AB"}
        got = {k: v for k, v in got.items() if k[0] in "AB"}
        # Excel names the value field after the function it chose when it built the pivot.
        got.pop("B3", None)
        want.pop("B3", None)
    assert got == want
    if first_column_only:
        return
    buf = io.BytesIO()
    wb.save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    for tag in TAGS:
        found = re.search(rf"<{tag}[ >/].*?(?:</{tag}>|/>)", xml, re.S)
        assert (found[0] if found else None) == REF[case]["xml"][tag], tag


@pytest.mark.parametrize("case", CASES)
def test_check_and_refresh_keep_a_pivot_with_empty_groups(case, tmp_path):
    path = tmp_path / "b.xlsx"
    build(case).save(path)
    assert xlpivot.check(path).ok, str(xlpivot.check(path))
    before = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert xlpivot.refresh(path).ok
    after = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert before == after


def test_a_group_that_gets_numbers_later_is_filled_by_refresh(tmp_path):
    path = tmp_path / "g.xlsx"
    build("n_average_rows").save(path)
    wb = openpyxl.load_workbook(path)
    for row in range(6, 10):
        wb["Data"].cell(row, 5).value = 100
    wb.save(path)
    assert not xlpivot.check(path).ok
    assert xlpivot.refresh(path).ok and xlpivot.check(path).ok
    assert openpyxl.load_workbook(path)["Summary"]["B6"].value == 100
