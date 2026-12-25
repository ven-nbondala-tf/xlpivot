"""xlpivot.refresh: recalculate pivots from their current source, without Excel."""

import zipfile

import openpyxl
import pytest
from helpers import as_table, workbook

import xlpivot
from xlpivot.errors import UnsupportedPivotFeature

NEW = [["North", "Q1", "Online", "Gadget", 70, 7], ["East", "Q3", "Store", "Widget", 30, 3]]


def build(tmp_path, *, table=False, name="a.xlsx", **kw):
    wb = workbook()
    if table:
        as_table(wb)
    source = "SalesTable" if table else wb["Data"]
    opts = {"rows": ["Region"], "values": {"Revenue": "sum"}} | kw
    xlpivot.add(source, target=wb["Summary"]["A3"], name="P", **opts)
    path = tmp_path / name
    wb.save(path)
    return path


def grow(path, rows=NEW, table=None):
    wb = openpyxl.load_workbook(path)
    data = wb["Data"]
    for row in rows:
        data.append(row)
    if table:
        wb["Data"].tables[table].ref = data.dimensions
    wb.save(path)


def part(path, name="xl/pivotTables/pivotTable1.xml"):
    with zipfile.ZipFile(path) as z:
        return z.read(name)


def grid(path, rows=14, cols=4):
    ws = openpyxl.load_workbook(path)["Summary"]
    return [[c.value for c in r] for r in ws.iter_rows(min_row=3, max_row=rows, max_col=cols)]


@pytest.mark.parametrize(
    "kw",
    [
        {},
        {"columns": ["Quarter"]},
        {"rows": ["Region", "Product"], "layout": "tabular", "repeat_item_labels": True},
        {"rows": ["Region", "Product"], "layout": "outline", "subtotal_position": "bottom"},
        {"rows": ["Region", "Product"], "classic": True, "columns": ["Quarter"]},
        {"rows": ["Region", "Product"], "subtotals": {"Region": False}},
        {"values": {"Revenue": ("sum", "currency"), "Units": ("average", "number2")}},
        {"rows": [], "columns": ["Quarter"]},
        {"values_on_rows": True, "values": [("Revenue", "sum"), ("Units", "sum")]},
        {"filters": ["Channel"], "grand_total_row": False},
        {"row_header_caption": "Area", "column_header_caption": "Period", "columns": ["Quarter"]},
        {"style": "PivotStyleDark3", "refresh_on_open": True},
    ],
)
def test_refreshing_an_unchanged_file_rewrites_the_same_pivot(tmp_path, kw):
    path = build(tmp_path, **kw)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    assert part(out) == part(path)
    assert grid(out) == grid(path)
    assert xlpivot.check(out).ok


def test_a_source_that_gains_rows_is_picked_up(tmp_path):
    path = build(tmp_path)
    grow(path)
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F13"
    report = xlpivot.refresh(path)
    assert report.ok and xlpivot.check(path).ok
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F15"
    ws = openpyxl.load_workbook(path)["Summary"]
    totals = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(4, 12) if ws.cell(r, 1).value}
    expect: dict[str, float] = {}
    for row in [*workbook()["Data"].iter_rows(min_row=2, values_only=True), *NEW]:
        expect[row[0]] = expect.get(row[0], 0) + row[4]
    expect["Grand Total"] = sum(expect.values())
    assert totals == expect


def test_a_new_item_resizes_the_pivot(tmp_path):
    path = build(tmp_path)
    before = openpyxl.load_workbook(path)["Summary"]._pivots[0].location.ref
    grow(path, [["Overseas", "Q1", "Online", "Widget", 5, 1]])
    report = xlpivot.refresh(path)
    item = report.pivots[0]
    assert item.before == before and item.after != before and item.status == "refreshed"
    assert xlpivot.check(path).ok


def test_a_table_that_was_extended_is_followed(tmp_path):
    path = build(tmp_path, table=True)
    grow(path, table="SalesTable")
    assert not xlpivot.check(path).ok
    assert xlpivot.refresh(path).ok and xlpivot.check(path).ok


def test_without_extend_source_the_old_range_is_kept(tmp_path):
    path = build(tmp_path)
    grow(path)
    report = xlpivot.refresh(path, extend_source=False)
    assert report.ok
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F13"


def test_out_leaves_the_original_alone(tmp_path):
    path = build(tmp_path)
    grow(path)
    original = path.read_bytes()
    out = tmp_path / "out.xlsx"
    xlpivot.refresh(path, out)
    assert path.read_bytes() == original
    assert xlpivot.check(out).ok


def test_growing_into_occupied_cells_is_refused_and_nothing_changes(tmp_path):
    path = build(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Summary"]["A9"] = "notes"  # the pivot ends at row 8 and will need more rows
    wb.save(path)
    before = grid(path)
    grow(path, [["Overseas", "Q1", "Online", "Widget", 5, 1], ["Asia", "Q1", "Store", "Cog", 4, 1]])
    report = xlpivot.refresh(path)
    item = report.pivots[0]
    assert item.status == "not refreshed" and "A9" in " ".join(item.notes)
    assert not report.ok
    ws = openpyxl.load_workbook(path)["Summary"]
    assert ws["A9"].value == "notes"
    assert grid(path) == before


def test_a_pivot_xlpivot_cannot_model_is_reported_and_the_others_still_refresh(tmp_path):
    wb = workbook()
    for name, target in (("P", "A3"), ("Q", "F3")):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"][target],
            name=name,
            rows=["Region"],
            values={"Revenue": "sum"},
        )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for n, data in parts.items():
        if n.startswith("xl/pivotTables/pivotTable") and b'name="Q"' in data:
            parts[n] = data.replace(
                b'<pivotField axis="axisRow"', b'<pivotField axis="axisRow" insertBlankRow="1"', 1
            )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    grow(path)
    report = xlpivot.refresh(path)
    by_name = {p.name: p for p in report.pivots}
    assert by_name["P"].status == "refreshed"
    assert by_name["Q"].status == "not refreshed" and "blank rows" in " ".join(by_name["Q"].notes)
    assert not report.ok


def test_a_file_with_a_chart_is_refused_untouched(tmp_path):
    from openpyxl.chart import BarChart, Reference

    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    chart = BarChart()
    chart.add_data(Reference(wb["Data"], min_col=5, min_row=1, max_row=5), titles_from_data=True)
    wb["Data"].add_chart(chart, "J2")
    path = tmp_path / "a.xlsx"
    wb.save(path)
    original = path.read_bytes()
    with pytest.raises(UnsupportedPivotFeature, match="charts"):
        xlpivot.refresh(path)
    assert path.read_bytes() == original


def test_a_file_with_formulas_is_refused(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    wb["Summary"]["H1"] = "=1+1"
    path = tmp_path / "a.xlsx"
    wb.save(path)
    with pytest.raises(UnsupportedPivotFeature, match="formulas"):
        xlpivot.refresh(path)


def test_a_file_without_pivots_gives_an_empty_report(tmp_path):
    wb = workbook()
    path = tmp_path / "a.xlsx"
    wb.save(path)
    report = xlpivot.refresh(path)
    assert report.pivots == [] and report.ok


def test_the_report_reads_clearly(tmp_path):
    path = build(tmp_path)
    grow(path, [["Overseas", "Q1", "Online", "Widget", 5, 1]])
    text = str(xlpivot.refresh(path))
    assert "P (Summary!" in text and "refreshed" in text and "->" in text


def test_the_pivot_source_may_be_on_the_same_sheet_as_its_target(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Data"]["J3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    grow(path)
    assert xlpivot.refresh(path).ok and xlpivot.check(path).ok


def test_a_failed_rebuild_restores_cells_exactly_including_text_that_looks_like_a_formula(
    tmp_path, monkeypatch
):
    import sys

    refresh_module = sys.modules["xlpivot.refresh"]
    from xlpivot.errors import PivotValidationError

    wb = workbook()
    data = wb["Data"]
    data["A3"].value = "=SUM(1)"
    data["A3"].data_type = "s"
    for name, target in (("P", "A3"), ("Q", "F3")):
        xlpivot.add(
            data,
            target=wb["Summary"][target],
            name=name,
            rows=["Region"],
            values={"Revenue": "sum"},
        )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    before = grid(path, cols=8)
    real = refresh_module.add

    def fail_for_p(*args, **kw):
        if kw["name"] == "P":
            raise PivotValidationError("forced")
        return real(*args, **kw)

    monkeypatch.setattr(refresh_module, "add", fail_for_p)
    report = xlpivot.refresh(path)
    by_name = {p.name: p for p in report.pivots}
    assert by_name["P"].status == "not refreshed" and by_name["Q"].status == "refreshed"
    saved = openpyxl.load_workbook(path)["Summary"]
    after = grid(path, cols=8)
    assert [r[:2] for r in after] == [r[:2] for r in before]
    labels = [
        c for row in saved.iter_rows(min_col=1, max_col=1) for c in row if c.value == "=SUM(1)"
    ]
    assert labels and all(c.data_type == "s" for c in labels)


def test_a_crafted_location_cannot_make_refresh_loop_over_the_whole_sheet(tmp_path):
    import time

    path = build(tmp_path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/pivotTables/pivotTable1.xml"
    parts[name] = parts[name].replace(b'ref="A3:B7"', b'ref="A1:XFD1048576"')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    start = time.time()
    report = xlpivot.refresh(path)
    assert time.time() - start < 30
    assert len(report.pivots) == 1


def test_a_pivot_without_a_valid_location_is_reported(tmp_path):
    path = build(tmp_path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/pivotTables/pivotTable1.xml"
    parts[name] = parts[name].replace(b'ref="A3:B7"', b'ref=""')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    item = xlpivot.refresh(path).pivots[0]
    assert item.status == "not refreshed" and "location" in " ".join(item.notes)
