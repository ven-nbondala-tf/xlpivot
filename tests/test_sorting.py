"""Sorted fields, compared with pivots Excel for Mac built over the same data and then sorted.

Excel sorted each field with its own command. The cell values, the pivot definition and the
axis fields (with their sort attributes and item order) must equal what xlpivot writes. The
cases also pin the rules Excel followed for blanks and for ties when sorting by value.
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
from xlpivot.errors import PivotValidationError

REF = json.loads((pathlib.Path(__file__).parent / "golden/sorting/excel_sorting.json").read_text())
V1 = {"Revenue": "sum"}
DESC = {"Region": "descending"}
ASC = {"Region": "ascending"}
CASES = {
    "s01_row_asc": ({}, dict(rows=["Region"], sort=ASC)),
    "s02_row_desc": ({}, dict(rows=["Region"], sort=DESC)),
    "s03_by_value_desc": ({}, dict(rows=["Region"], sort_by_value=DESC)),
    "s04_by_value_asc": ({}, dict(rows=["Region"], sort_by_value=ASC)),
    "s05_two_rows": (
        {},
        dict(rows=["Region", "Product"], sort={"Region": "desc", "Product": "asc"}),
    ),
    "s06_col_desc": ({}, dict(rows=["Region"], columns=["Quarter"], sort={"Quarter": "desc"})),
    "s07_blank_desc": ({"blank": 0}, dict(rows=["Region"], sort=DESC)),
    "s08_blank_asc": ({"blank": 0}, dict(rows=["Region"], sort=ASC)),
    "s09_tie_value_desc": ({"add": (8, 170)}, dict(rows=["Region"], sort_by_value=DESC)),
    "s10_tie_value_asc": ({"add": (8, 170)}, dict(rows=["Region"], sort_by_value=ASC)),
    "s11_blank_value_desc": ({"blank": 0}, dict(rows=["Region"], sort_by_value=DESC)),
    "s12_tie2_value_desc": ({"add": (8, 400)}, dict(rows=["Region"], sort_by_value=DESC)),
    "s13_tie2_value_asc": ({"add": (8, 400)}, dict(rows=["Region"], sort_by_value=ASC)),
}
TAGS = ("location", "rowFields", "rowItems", "colFields", "colItems", "dataFields")


def data(change):
    rows = [list(r) for r in BASE]
    if "blank" in change:
        rows[change["blank"]][0] = None
    if "add" in change:
        i, extra = change["add"]
        rows[i][4] += extra
    return rows


def build(case):
    change, options = CASES[case]
    wb = workbook(data(change))
    options = {"values": V1, **options}
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1", **options)
    return wb


@pytest.mark.parametrize("case", sorted(CASES))
def test_sorting_matches_excel(case):
    wb = build(case)
    got = {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }
    assert got == REF[case]["cells"]
    buf = io.BytesIO()
    wb.save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    for tag in TAGS:
        found = re.search(rf"<{tag}[ >/].*?(?:</{tag}>|/>)", xml, re.S)
        assert (found[0] if found else None) == REF[case]["xml"][tag], tag
    axis = [
        f
        for f in re.findall(r"<pivotField(?=[ />])[^>]*?(?:/>|>.*?</pivotField>)", xml, re.S)
        if "axis=" in f.split(">")[0]
    ]
    assert axis == REF[case]["axis_fields"]


@pytest.mark.parametrize("case", sorted(CASES))
def test_check_calls_a_sorted_pivot_current(case, tmp_path):
    path = tmp_path / "s.xlsx"
    build(case).save(path)
    assert xlpivot.check(path).ok, str(xlpivot.check(path))


@pytest.mark.parametrize(
    "case", ["s02_row_desc", "s03_by_value_desc", "s05_two_rows", "s06_col_desc"]
)
def test_a_refresh_keeps_the_sort_and_takes_in_new_rows(case, tmp_path):
    path = tmp_path / "s.xlsx"
    build(case).save(path)
    wb = openpyxl.load_workbook(path)
    wb["Data"].append(["South", "Q3", "Online", "Cog", 5000, 1])
    wb.save(path)
    assert xlpivot.refresh(path).ok
    assert xlpivot.check(path).ok
    ws = openpyxl.load_workbook(path)["Summary"]
    labels = [c.value for c in ws["A"] if c.value]
    if case == "s03_by_value_desc":
        assert labels[1] == "South"  # 5000 is now the largest
    elif case == "s02_row_desc":
        assert labels[1:5] == ["West", "South", "North", "East"]


def test_a_stale_sorted_pivot_is_reported_stale(tmp_path):
    path = tmp_path / "s.xlsx"
    build("s03_by_value_desc").save(path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["E2"] = 99999
    wb.save(path)
    assert not xlpivot.check(path).ok


def test_the_sort_requests_are_checked():
    wb = workbook()

    def add(**kw):
        opts = {"rows": ["Region"], "values": V1, **kw}
        xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", **opts)

    with pytest.raises(PivotValidationError, match="ascending' or 'descending"):
        add(sort={"Region": "sideways"})
    with pytest.raises(PivotValidationError, match="not a row or column field"):
        add(sort={"Product": "asc"})
    with pytest.raises(PivotValidationError, match="sorted twice"):
        add(sort=ASC, sort_by_value=DESC)
    with pytest.raises(PivotValidationError, match="Sorting by value needs one row field"):
        add(rows=["Region", "Product"], sort_by_value=DESC)
    with pytest.raises(PivotValidationError, match="Sorting by value needs one row field"):
        add(values={"Revenue": "sum", "Units": "sum"}, sort_by_value=DESC)
    with pytest.raises(PivotValidationError, match="Sorting by value needs one row field"):
        add(columns=["Quarter"], sort_by_value=DESC)
    with pytest.raises(PivotValidationError, match="dict of field name"):
        add(sort="descending")


def test_sorting_by_value_refuses_an_item_with_no_numbers():
    rows = data({})
    for r in rows:
        if r[0] == "East":
            r[4] = None
    wb = workbook(rows)
    with pytest.raises(PivotValidationError, match="needs a number for every item of 'Region'"):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A3"],
            name="P",
            rows=["Region"],
            values={"Revenue": "count"} if False else V1,
            sort_by_value=DESC,
        )


def test_an_unsorted_pivot_writes_no_sort_attribute():
    buf = io.BytesIO()
    wb = workbook()
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values=V1)
    wb.save(buf)
    assert "sortType" not in zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
