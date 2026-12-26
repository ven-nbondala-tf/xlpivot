"""The outline, tabular and classic layouts, with and without values on rows, compared with pivots
Excel for Mac built itself over the same 32 source rows (56 pivots, L01 to L12 and V01 to V08).

For each case the cells, the pivot definition (location, fields, items, data fields, flags) and
the layout flags on the pivot element must equal what xlpivot writes.
"""

import io
import json
import math
import pathlib
import re
import zipfile

import openpyxl
import pytest

import xlpivot

DATA = json.loads((pathlib.Path(__file__).parent / "golden/layouts-excel/layouts.json").read_text())
IGNORED_ROOT = {"xr:uid", "cacheId", "xmlns:mc", "mc:Ignorable", "xmlns:xr", "createdVersion"}
TAGS = (
    "location", "pivotFields", "rowFields", "rowItems", "colFields", "colItems", "pageFields",
    "dataFields", "pivotTableStyleInfo",
)  # fmt: skip


def source():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for row in DATA["source"]:
        ws.append(row)
    return wb


def build(spec):
    wb = source()
    sheet = wb.create_sheet("Pivot", 0)
    values = dict(v.split(":") for v in spec["values"].split(","))
    options = spec["opts"].split(",")
    kw = {
        "rows": spec["rows"].split(","),
        "columns": [c for c in spec["cols"].split(",") if c],
        "filters": [c for c in spec["filters"].split(",") if c],
        "values": values,
        "name": "PivotTable1",
        "layout": "tabular" if spec["lay"] == "classic" else spec["lay"],
        "classic": spec["lay"] == "classic",
        "repeat_item_labels": "rep" in options,
        "values_on_rows": "vor" in options,
    }
    if "top" in options:
        kw["subtotal_position"] = "top"
    for option in options:
        if option.startswith("nosub="):
            kw["subtotals"] = {option[6:]: False}
    if "nogtbottom" in options:
        kw["grand_total_row"] = False
    if "nogtright" in options:
        kw["grand_total_column"] = False
    xlpivot.add(wb["Data"], target=sheet["A3"], **kw)
    buf = io.BytesIO()
    wb.save(buf)
    return buf


def parts(xml):
    root = dict(
        re.findall(r'(\S+?)="([^"]*)"', re.search(r"<pivotTableDefinition ([^>]*)>", xml)[1])
    )
    found = {}
    for tag in TAGS:
        m = re.search(rf"<{tag}[ >].*?</{tag}>", xml, re.S) or re.search(rf"<{tag}[^>]*/>", xml)
        found[tag] = m[0] if m else None
    return {k: v for k, v in root.items() if k not in IGNORED_ROOT}, found


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(a, b, rel_tol=1e-9)
    return a == b


@pytest.mark.parametrize("name", sorted(DATA["cases"]))
def test_matches_excel(name):
    case = DATA["cases"][name]
    buf = build(case["spec"])
    ws = openpyxl.load_workbook(buf)["Pivot"]
    cells = {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}
    assert set(cells) == set(case["cells"])
    assert all(same(cells[k], case["cells"][k]) for k in cells), name
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    root, found = parts(xml)
    assert root == case["root"]
    assert found == case["xml"]


def test_there_are_56_cases():
    assert len(DATA["cases"]) == 56


def test_files_with_the_old_header_captions_still_check_as_current(tmp_path):
    """xlpivot before 0.13 wrote "Row Labels" and "Column Labels" in every layout."""
    spec = DATA["cases"]["L12-tabular"]["spec"]
    wb = openpyxl.load_workbook(build(spec))
    ws = wb["Pivot"]
    ws["A3"], ws["C3"], ws["D3"] = "Row Labels", "Column Labels", None
    path = tmp_path / "old.xlsx"
    wb.save(path)
    assert xlpivot.check(path).ok


@pytest.mark.parametrize(
    "extra",
    [
        {"columns": ["Quarter", "Channel"]},
        {"filters": ["Channel"]},
        {"values": {"Revenue": "sum"}},
        {"values": {"Revenue": "sum", "Units": "sum", "Revenue ": "max"}},
        {"sort": {"Region": "descending"}},
        {"show_values_as": {"Revenue": "percent_of_total"}},
    ],
)
@pytest.mark.parametrize("layout", ["outline", "tabular"])
def test_values_on_rows_outside_the_compared_shapes_is_refused(layout, extra):
    from xlpivot import UnsupportedPivotFeature

    wb = source()
    sheet = wb.create_sheet("Pivot", 0)
    kw = {"rows": ["Region", "Product"], "values": {"Revenue": "sum", "Units": "sum"}}
    kw.update(extra)
    if "Revenue " in kw["values"]:
        kw["values"] = [("Revenue", "sum"), ("Units", "sum"), ("Revenue", "max")]
    with pytest.raises((UnsupportedPivotFeature, xlpivot.PivotValidationError)):
        xlpivot.add(
            wb["Data"], target=sheet["A5"], name="P", layout=layout, values_on_rows=True, **kw
        )
