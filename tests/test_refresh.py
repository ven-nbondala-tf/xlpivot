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


def rewrite(path, edit):
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    edit(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


def test_refusal_messages_read_as_sentences(tmp_path):
    from xlpivot.errors import RefreshRefused

    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    wb["Summary"]["H1"] = "=1+1"
    path = tmp_path / "a.xlsx"
    wb.save(path)
    with pytest.raises(RefreshRefused) as err:
        xlpivot.refresh(path)
    text = str(err.value)
    assert text.startswith("The file holds formulas") and "does not support" not in text
    assert isinstance(err.value, UnsupportedPivotFeature)


def test_images_are_refused_when_pillow_is_missing(tmp_path, monkeypatch):
    import openpyxl.reader.drawings as drawings

    path = build(tmp_path)
    rewrite(path, lambda parts: parts.update({"xl/media/image1.png": b"not really a png"}))
    monkeypatch.setattr(drawings, "PILImage", None)
    original = path.read_bytes()
    with pytest.raises(UnsupportedPivotFeature, match="Pillow"):
        xlpivot.refresh(path)
    assert path.read_bytes() == original


def make_logo_file(tmp_path):
    pytest.importorskip("PIL")
    from openpyxl.drawing.image import Image
    from PIL import Image as PILImage

    logo = tmp_path / "logo.png"
    PILImage.new("RGB", (8, 8), "red").save(logo)
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    wb["Summary"].add_image(Image(str(logo)), "H1")
    path = tmp_path / "logo.xlsx"
    wb.save(path)
    return path


def media(path):
    with zipfile.ZipFile(path) as z:
        return [n for n in z.namelist() if n.startswith("xl/media/")]


def test_images_survive_a_refresh_when_pillow_is_installed(tmp_path):
    path = make_logo_file(tmp_path)
    grow(path)
    assert media(path)
    assert xlpivot.refresh(path).ok
    assert media(path)


def test_lost_images_leave_the_file_untouched(tmp_path, monkeypatch):
    import openpyxl.reader.drawings as drawings

    path = make_logo_file(tmp_path)
    original = path.read_bytes()
    monkeypatch.setattr(drawings, "PILImage", None)  # openpyxl now drops images silently
    import sys

    monkeypatch.setattr(sys.modules["xlpivot.refresh"], "_keeps_images", lambda: True)
    with pytest.raises(UnsupportedPivotFeature, match="every image") as err:
        xlpivot.refresh(path)
    assert "xlpivot[images]" in str(err.value)
    assert path.read_bytes() == original


def test_a_source_that_loses_its_last_row_shrinks_the_pivot(tmp_path):
    path = build(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"].delete_rows(13)
    wb.save(path)
    assert xlpivot.refresh(path).ok
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F12"
    assert xlpivot.check(path).ok


def test_a_deleted_middle_row_shrinks_the_source(tmp_path):
    path = build(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"].delete_rows(5)
    wb.save(path)
    assert xlpivot.refresh(path).ok
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F12"


def test_a_cleared_last_row_shrinks_the_source(tmp_path):
    path = build(tmp_path)
    wb = openpyxl.load_workbook(path)
    for cell in wb["Data"][13]:
        cell.value = None
    wb.save(path)
    assert xlpivot.refresh(path).ok
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F12"


def test_a_cleared_middle_row_is_still_reported_as_empty(tmp_path):
    path = build(tmp_path)
    wb = openpyxl.load_workbook(path)
    for cell in wb["Data"][6]:
        cell.value = None
    wb.save(path)
    item = xlpivot.refresh(path).pivots[0]
    assert item.status == "not refreshed" and "empty" in " ".join(item.notes)


def test_a_source_with_no_data_rows_is_refused(tmp_path):
    path = build(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"].delete_rows(2, 12)
    wb.save(path)
    item = xlpivot.refresh(path).pivots[0]
    assert item.status == "not refreshed" and "data row" in " ".join(item.notes)


FORMATTING = {
    "formats": '<formats count="1"><format dxfId="0"><pivotArea type="all"/></format></formats>',
    "conditionalFormats": (
        '<conditionalFormats count="1"><conditionalFormat priority="1">'
        '<pivotAreas count="1"><pivotArea type="all"/></pivotAreas>'
        "</conditionalFormat></conditionalFormats>"
    ),
    "chartFormats": (
        '<chartFormats count="1"><chartFormat chart="0" format="0">'
        '<pivotArea type="all"/></chartFormat></chartFormats>'
    ),
}


@pytest.mark.parametrize("tag", sorted(FORMATTING))
def test_a_pivot_with_formatting_from_excel_is_not_refreshed(tmp_path, tag):
    path = build(tmp_path)
    child = FORMATTING[tag].encode()

    def edit(parts):
        name = "xl/pivotTables/pivotTable1.xml"
        parts[name] = parts[name].replace(
            b"<pivotTableStyleInfo", child + b"<pivotTableStyleInfo", 1
        )

    grow(path)
    rewrite(path, edit)
    item = xlpivot.refresh(path).pivots[0]
    assert item.status == "not refreshed"
    assert f"formatting set in Excel ({tag})" in " ".join(item.notes)


def test_check_notes_rows_below_the_saved_range(tmp_path):
    path = build(tmp_path)
    grow(path)
    report = xlpivot.check(path)
    assert report.ok and report.pivots[0].status == "current"
    assert "2 more rows below its saved range Data!A1:F13".replace("Data!", "") in " ".join(
        report.pivots[0].notes
    )
    assert report.warnings and report.warnings[0].startswith("P: ")
    assert f"xlpivot refresh {path}" in str(report)
    assert xlpivot.refresh(path).ok
    assert xlpivot.check(path).warnings == []


def test_check_has_no_note_for_a_table_or_an_exact_range(tmp_path):
    assert xlpivot.check(build(tmp_path)).warnings == []
    assert xlpivot.check(build(tmp_path, table=True, name="t.xlsx")).warnings == []


def cache_part(path):
    with zipfile.ZipFile(path) as z:
        return next(n for n in z.namelist() if "pivotCacheDefinition" in n and n.endswith(".xml"))


@pytest.mark.parametrize("ref", ["A1:XFD30000", "A1:XFD1048576", "A1:F2000000", "A5:A1", ""])
def test_a_crafted_source_range_is_reported_quickly(tmp_path, ref):
    import time

    path = build(tmp_path)
    grow(path)

    def edit(parts):
        name = cache_part(path)
        parts[name] = parts[name].replace(b'ref="A1:F13"', f'ref="{ref}"'.encode())

    rewrite(path, edit)
    start = time.time()
    report = xlpivot.refresh(path)
    assert time.time() - start < 2
    assert len(report.pivots) == 1
    assert report.pivots[0].status in ("refreshed", "not refreshed")


def test_rows_with_data_depends_on_the_cells_that_exist():
    from xlpivot.source import rows_with_data

    ws = openpyxl.Workbook().active
    ws["B2"], ws["B3"], ws["XFD9"], ws["C500000"] = 1, 2, 3, 4
    assert rows_with_data(ws, 1, 3, 1) == {2, 3, 500000}
    assert rows_with_data(ws, 1, 16384, 2) == {3, 9, 500000}
    assert rows_with_data(ws, 4, 5, 0) == set()


def test_check_counts_rows_below_a_wide_range_without_scanning_it(tmp_path):
    import time

    path = build(tmp_path)
    grow(path, [["Overseas", "Q1", "Online", "Widget", 5, 1]] * 3)
    start = time.time()
    report = xlpivot.check(path)
    assert time.time() - start < 5
    assert "3 more rows" in " ".join(report.pivots[0].notes)


def test_check_note_uses_it_for_one_row_and_them_for_more(tmp_path):
    one = build(tmp_path, name="one.xlsx")
    grow(one, NEW[:1])
    text = " ".join(xlpivot.check(one).pivots[0].notes)
    assert "1 more row below" in text and text.endswith("include it.")
    two = build(tmp_path, name="two.xlsx")
    grow(two)
    assert " ".join(xlpivot.check(two).pivots[0].notes).endswith("include them.")
