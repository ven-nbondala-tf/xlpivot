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


def test_a_pivot_whose_cells_did_not_change_keeps_its_sheet_part_byte_for_byte(tmp_path):
    import re
    import zipfile

    from helpers import workbook

    import xlpivot

    wb = workbook()
    data = wb["Data"]
    other = wb.create_sheet("East only")
    xlpivot.add(
        data, target=wb["Summary"]["A3"], name="All", rows=["Region"], values={"Revenue": "sum"}
    )
    xlpivot.add(
        data,
        target=other["A3"],
        name="EastOnly",
        rows=["Region"],
        values={"Revenue": "sum"},
        filters=["Channel"],
        filter_values={"Channel": ["Online"]},
        hide_items={"Region": ["West", "North"]},
    )
    path = tmp_path / "two.xlsx"
    xlpivot.save(wb, path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = next(
        n
        for n in parts
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n) and b'r="E6"' in parts[n]
    )
    parts[sheet] = re.sub(
        rb'(<c r="E6"[^>]*><v>)300(</v>)', rb"\g<1>310\g<2>", parts[sheet], count=1
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in parts.items():
            z.writestr(n, blob)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok and xlpivot.check(out).ok
    with zipfile.ZipFile(out) as z:
        after = {n: z.read(n) for n in z.namelist()}
    changed = [
        n
        for n in parts
        if n.startswith("xl/worksheets/sheet") and parts[n] != after[n] and n != sheet
    ]
    assert len(changed) == 1, changed  # the Summary sheet; the East-only sheet is untouched


def test_shared_items_are_read_as_typed_values():
    import datetime as dt
    from xml.etree import ElementTree as ET

    from xlpivot.check import _M
    from xlpivot.refresh import _keep_new_items_out, _typed_item

    def node(tag, v=None):
        e = ET.Element(_M + tag)
        if v is not None:
            e.set("v", v)
        return e

    assert _typed_item(node("n", "1.5")) == 1.5
    assert _typed_item(node("b", "1")) is True
    assert _typed_item(node("d", "2026-01-05T00:00:00")) == dt.datetime(2026, 1, 5)
    assert _typed_item(node("s", "East")) == "East"
    assert _typed_item(node("m")) is None
    assert _keep_new_items_out((("Region", ("West",)),), None, None, {"Region"}) == (
        ("Region", ("West",)),
    )


def test_a_timeline_on_a_changed_field_still_blocks_the_refresh(tmp_path):
    import re
    import zipfile

    from test_refresh_excel_built import parts, slicer_edited

    import xlpivot

    path = slicer_edited(tmp_path, new_region=True)
    data = parts(path)
    cache_id = re.search(r'pivotCacheId="(\d+)"', data["xl/slicerCaches/slicerCache1.xml"].decode())
    assert cache_id
    data["xl/timelineCaches/timelineCache1.xml"] = (
        '<timelineCacheDefinition sourceName="Region">'
        f'<pivotTables/><data><tabular pivotCacheId="{cache_id.group(1)}"/></data>'
        "</timelineCacheDefinition>"
    ).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in data.items():
            z.writestr(name, blob)
    report = xlpivot.refresh(path, tmp_path / "out.xlsx")
    assert not report.ok
    assert any("timeline" in " ".join(p.notes) for p in report.pivots)
