"""Layouts compared with pivots Excel for Mac built from the same fields.

For each case Excel built the pivot over the same source. The cell values, and the location,
field and item lists of its pivot definition, must equal what xlpivot writes.
"""

import io
import json
import pathlib
import re
import zipfile

import pytest
from helpers import workbook

import xlpivot

REF = json.loads((pathlib.Path(__file__).parent / "golden/layouts/excel_layouts.json").read_text())
V1 = {"Revenue": "sum"}
V2 = {"Revenue": "sum", "Units": "sum"}
CASES = {
    "c01_r2c1": dict(rows=["Region", "Product"], columns=["Quarter"], values=V1),
    "c02_r2v2": dict(rows=["Region", "Product"], values=V2),
    "c03_r2c1v2": dict(rows=["Region", "Product"], columns=["Quarter"], values=V2),
    "c04_r1c2v2": dict(rows=["Region"], columns=["Quarter", "Channel"], values=V2),
    "c05_r3c1": dict(rows=["Region", "Quarter", "Product"], columns=["Channel"], values=V1),
    "c06_r3c2": dict(rows=["Region", "Quarter"], columns=["Channel", "Product"], values=V1),
    "c07_r0c1": dict(rows=[], columns=["Quarter"], values=V1),
    "c08_r0c2": dict(rows=[], columns=["Quarter", "Channel"], values=V1),
    "c09_r1v2_rows": dict(rows=["Region"], values=V2, values_on_rows=True),
    "c11_r1v4": dict(rows=["Region"], values=V2),
    "c12_nogrand": dict(
        rows=["Region", "Product"],
        columns=["Quarter"],
        values=V1,
        grand_total_row=False,
        grand_total_column=False,
    ),
    "r3_compact": dict(rows=["Region", "Quarter", "Product"], values=V1),
}
TAGS = ("location", "rowFields", "rowItems", "colFields", "colItems", "dataFields")


@pytest.mark.parametrize("case", sorted(CASES))
def test_layout_matches_excel(case):
    wb = workbook()
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1", **CASES[case])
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


# Grids Excel for Mac drew when it refreshed files written by xlpivot with the layout flags set.
# Excel for Mac cannot switch an existing pivot to tabular or outline from AppleScript, so the
# refreshed file is the reference. Keys are "row,column" with 1 as the first row of the sheet.
GRIDS = json.loads(
    (pathlib.Path(__file__).parent / "golden/layouts/excel_refresh_grids.json").read_text()
)
SHAPES = {
    "s1": dict(rows=["Region"], values=V1),
    "s2": dict(rows=["Region", "Product"], values=V1),
    "s3": dict(rows=["Region", "Product"], columns=["Quarter"], values=V1),
    "s4": dict(rows=["Region", "Quarter", "Product"], columns=["Channel"], values=V2),
    "s5": dict(rows=["Region", "Product"], columns=["Quarter", "Channel"], values=V1),
    "s6": dict(rows=["Region", "Product"], values=V1, subtotals=False),
}
MODES = {
    "tab": dict(layout="tabular"),
    "out": dict(layout="outline"),
    "cls": dict(classic=True),
}


@pytest.mark.parametrize("name", sorted(GRIDS))
def test_layout_grid_matches_excel_refresh(name):
    shape, mode = name.split("_")
    wb = workbook()
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", **SHAPES[shape], **MODES[mode])
    got = {
        f"{c.row},{c.column}": c.value
        for line in wb["Summary"].iter_rows()
        for c in line
        if c.value is not None
    }
    want = {k: v for k, v in GRIDS[name].items() if int(k.split(",")[0]) < 40}
    assert got == want


def test_classic_without_a_row_field_is_refused():
    from xlpivot.errors import UnsupportedPivotFeature

    wb = workbook()
    with pytest.raises(UnsupportedPivotFeature, match="classic layout without a row field"):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A3"],
            name="P",
            rows=[],
            columns=["Quarter"],
            values=V1,
            classic=True,
        )
