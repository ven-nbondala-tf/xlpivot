"""refresh changes the pivot parts and the pivot's cells, and copies every other part as it was."""

import re
import zipfile

import openpyxl
import pytest
from helpers import workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill

import xlpivot
from xlpivot.errors import RefreshRefused

NEW = [["North", "Q1", "Online", "Gadget", 70, 7], ["East", "Q3", "Store", "Widget", 30, 3]]


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def is_pivot_part(name):
    return name.startswith(("xl/pivotTables/pivotTable", "xl/pivotCache/pivotCache"))


def rich_file(tmp_path):
    """A pivot next to a chart, a formula, conditional formatting and a title."""
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    summary = wb["Summary"]
    summary["H1"] = "Quarterly report"
    summary["H2"] = "=1+1"
    summary["H3"] = "=SUM(Data!E2:E5)"
    chart = BarChart()
    chart.add_data(Reference(wb["Data"], min_col=5, min_row=1, max_row=5), titles_from_data=True)
    wb["Data"].add_chart(chart, "J2")
    summary.conditional_formatting.add(
        "B4:B9",
        CellIsRule(
            operator="greaterThan", formula=["100"], fill=PatternFill("solid", bgColor="FFC7CE")
        ),
    )
    summary.column_dimensions["H"].width = 30
    path = tmp_path / "rich.xlsx"
    wb.save(path)
    return path


def grow(path, rows=NEW):
    """Add rows to the source without going through openpyxl's writer again."""
    wb = openpyxl.load_workbook(path)
    for row in rows:
        wb["Data"].append(row)
    out = path.with_name("grown-" + path.name)
    wb.save(out)
    return out


def sheet_part(path, sheet="Summary"):
    with zipfile.ZipFile(path) as z:
        wb_xml = z.read("xl/workbook.xml").decode()
        rid = re.search(rf'<sheet [^>]*name="{sheet}"[^>]*r:id="([^"]+)"', wb_xml).group(1)
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        target = re.search(
            rf'<Relationship [^>]*Id="{rid}"[^>]*Target="([^"]+)"', rels
        ) or re.search(rf'<Relationship [^>]*Target="([^"]+)"[^>]*Id="{rid}"', rels)
        return "xl/" + target.group(1).lstrip("/").removeprefix("xl/")


def test_only_the_pivot_parts_and_the_pivot_sheet_change(tmp_path):
    source = rich_file(tmp_path)
    grown = grow(source)
    # the grown file went through openpyxl, so refresh starts from a file whose other parts are
    # the ones openpyxl wrote; those are what must come out identical
    before = parts(grown)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(grown, out)
    assert report.ok, str(report)
    after = parts(out)
    assert list(after) == list(before)
    summary = sheet_part(grown)
    changed = {n for n in before if before[n] != after[n]}
    assert changed, "nothing was refreshed"
    assert all(is_pivot_part(n) or n == summary for n in changed), sorted(changed)
    assert xlpivot.check(out).ok


def test_charts_formulas_and_formatting_are_kept_and_the_numbers_are_current(tmp_path):
    grown = grow(rich_file(tmp_path))
    out = tmp_path / "out.xlsx"
    assert xlpivot.refresh(grown, out).ok
    wb = openpyxl.load_workbook(out)
    assert len(wb["Data"]._charts) == 1
    assert wb["Summary"]["H2"].value == "=1+1" and wb["Summary"]["H1"].value == "Quarterly report"
    assert wb["Summary"]["H3"].value == "=SUM(Data!E2:E5)"
    assert wb["Summary"].column_dimensions["H"].width == 30
    assert wb["Summary"].conditional_formatting
    values = {
        r[0].value: r[1].value for r in wb["Summary"].iter_rows(min_row=4, max_row=9, max_col=2)
    }
    assert values["East"] is not None and values["Grand Total"] is not None
    assert xlpivot.check(out).ok


def test_the_sheet_part_keeps_everything_outside_the_pivot_cells(tmp_path):
    grown = grow(rich_file(tmp_path))
    out = tmp_path / "out.xlsx"
    xlpivot.refresh(grown, out)
    name = sheet_part(grown)
    old, new = parts(grown)[name].decode(), parts(out)[name].decode()
    strip = lambda text: re.sub(r"<sheetData.*</sheetData>", "", text, flags=re.S)  # noqa: E731
    dimension = lambda text: re.sub(r"<dimension[^>]*/>", "", text)  # noqa: E731
    assert dimension(strip(old)) == dimension(strip(new))
    for row in ("1", "2"):  # the rows of the title and the formula are not touched
        old_row = re.search(rf'<row r="{row}".*?</row>', old, re.S).group(0)
        assert old_row in new


def test_a_pivot_that_grows_and_shrinks_keeps_other_cells_in_its_rows(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    wb["Summary"]["F4"] = "note beside the pivot"
    wb["Summary"]["A20"] = "below"
    path = tmp_path / "a.xlsx"
    wb.save(path)
    grown = grow(
        path,
        [["Overseas", "Q1", "Online", "Gadget", 5, 1], ["Asia", "Q1", "Online", "Gadget", 5, 1]],
    )
    assert xlpivot.refresh(grown).ok
    ws = openpyxl.load_workbook(grown)["Summary"]
    assert ws["F4"].value == "note beside the pivot" and ws["A20"].value == "below"
    labels = [ws.cell(r, 1).value for r in range(4, 14)]
    assert "Overseas" in labels and "Asia" in labels and labels[-1] in ("Grand Total", None)
    assert xlpivot.check(grown).ok
    wb = openpyxl.load_workbook(grown)
    wb["Data"].delete_rows(13, 2)
    wb.save(grown)
    assert xlpivot.refresh(grown).ok
    ws = openpyxl.load_workbook(grown)["Summary"]
    assert "Overseas" not in [ws.cell(r, 1).value for r in range(4, 14)]
    assert ws["F4"].value == "note beside the pivot"


def _inject_formulas(path, with_results):
    """Make column E of the data sheet formulas, as a file saved by Excel has them."""
    data = parts(path)
    name = sheet_part(path, "Data")

    def to_formula(m):
        value = f"<v>{m.group(3)}</v>" if with_results else ""
        return f'<c r="E{m.group(1)}"{m.group(2)}><f>{m.group(3)}*1</f>{value}</c>'

    text = re.sub(r'<c r="E(\d+)"([^>]*?)><v>([^<]*)</v></c>', to_formula, data[name].decode())
    data[name] = re.sub(r'<c r="E1"[^>]*>.*?</c>', lambda m: m.group(0), text, flags=re.S).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in data.items():
            z.writestr(n, d)


def test_a_formula_in_the_source_is_read_through_its_saved_result(tmp_path):
    path = rich_file(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["E2"] = 777
    wb.save(path)
    _inject_formulas(path, with_results=True)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    ws = openpyxl.load_workbook(out)["Summary"]
    assert 1247 in [c.value for row in ws.iter_rows(min_row=4, max_row=9, max_col=2) for c in row]


def test_a_formula_in_the_source_without_a_saved_result_is_not_guessed(tmp_path):
    path = rich_file(tmp_path)
    _inject_formulas(path, with_results=False)
    original = path.read_bytes()
    report = xlpivot.refresh(path, tmp_path / "out.xlsx")
    assert not report.ok
    assert "formula" in " ".join(report.pivots[0].notes)
    assert parts(tmp_path / "out.xlsx") == parts(path)
    assert path.read_bytes() == original


def test_a_macro_file_is_refused_and_nothing_changes(tmp_path):
    path = rich_file(tmp_path)
    data = parts(path)
    data["xl/vbaProject.bin"] = b"macros"
    with zipfile.ZipFile(path, "w") as z:
        for n, d in data.items():
            z.writestr(n, d)
    original = path.read_bytes()
    with pytest.raises(RefreshRefused) as err:
        xlpivot.refresh(path)
    assert str(err.value).startswith("The file holds macros")
    assert path.read_bytes() == original


def add_slicer(path, field="Region", items=None):
    """Put a slicer cache into the package that points at the pivot cache, as Excel does."""
    data = parts(path)
    slicer = (
        "<slicerCacheDefinition "
        'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
        f'name="Slicer_{field}" sourceName="{field}"><pivotTables><pivotTable tabId="1" name="P"/>'
        '</pivotTables><data><tabular pivotCacheId="1"><items>'
        + "".join(f'<i x="{i}" s="1"/>' for i in range(items or 4))
        + "</items></tabular></data></slicerCacheDefinition>"
    )
    data["xl/slicerCaches/slicerCache1.xml"] = slicer.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in data.items():
            z.writestr(n, d)


def test_a_slicer_is_kept_when_its_items_did_not_change(tmp_path):
    path = rich_file(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["E2"] = 999  # numbers change, no item does
    wb.save(path)
    source = rich_file(tmp_path / "..") if False else None  # noqa: F841
    add_slicer(path)
    before = parts(path)
    report = xlpivot.refresh(path, tmp_path / "out.xlsx")
    assert report.ok, str(report)
    after = parts(tmp_path / "out.xlsx")
    assert after["xl/slicerCaches/slicerCache1.xml"] == before["xl/slicerCaches/slicerCache1.xml"]


def test_a_slicer_blocks_a_refresh_that_changes_its_items(tmp_path):
    path = rich_file(tmp_path)
    add_slicer(path)
    grown = grow(path, [["Overseas", "Q1", "Online", "Gadget", 5, 1]])
    add_slicer(grown)
    before = parts(grown)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(grown, out)
    assert not report.ok and "slicer" in " ".join(report.pivots[0].notes)
    assert parts(out) == before  # not one part changed


def test_a_number_format_the_file_has_no_cell_style_for_refuses_the_file(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=["Region"],
        values={"Revenue": ("sum", "currency")},
    )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    data = parts(path)
    cell_xfs = re.search(rb"<cellXfs.*?</cellXfs>", data["xl/styles.xml"], re.S).group(0)
    data["xl/styles.xml"] = data["xl/styles.xml"].replace(
        cell_xfs, re.sub(rb'numFmtId="(?!0")\d+"', b'numFmtId="0"', cell_xfs)
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in data.items():
            z.writestr(n, d)
    original = path.read_bytes()
    with pytest.raises(RefreshRefused, match="no cell style for the number format"):
        xlpivot.refresh(path)
    assert path.read_bytes() == original


def test_number_format_ids_follow_the_styles_of_the_file_not_of_the_new_parts(tmp_path):
    """The new parts are made in another workbook, whose styles number custom formats their own way.

    Excel found this: after a refresh the ids were swapped, and Excel laid the pivot out wrongly
    at its next refresh. The ids in the new parts must be the ones styles.xml of the file uses.
    """
    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=["Region"],
        values=[("Revenue", "sum", "currency"), ("Units", "average", '#,##0.0 "u"')],
    )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    data = parts(path)
    ids = sorted({int(i) for i in re.findall(rb'<numFmt numFmtId="(\d+)"', data["xl/styles.xml"])})
    assert len(ids) == 2
    low, high = ids

    def swap(blob):
        blob = re.sub(rb'numFmtId="%d"' % low, b'numFmtId="999999"', blob)
        blob = re.sub(rb'numFmtId="%d"' % high, b'numFmtId="%d"' % low, blob)
        return re.sub(rb'numFmtId="999999"', b'numFmtId="%d"' % high, blob)

    for name in data:
        if name == "xl/styles.xml" or is_pivot_part(name) or "worksheets/sheet" in name:
            data[name] = swap(data[name])
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in data.items():
            z.writestr(n, d)
    out = tmp_path / "out.xlsx"
    assert xlpivot.refresh(path, out).ok
    after = parts(out)
    codes = dict(
        (int(i), c.decode())
        for i, c in re.findall(
            rb'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', after["xl/styles.xml"]
        )
    )
    table = after["xl/pivotTables/pivotTable1.xml"].decode()
    used = re.findall(r'<dataField [^>]*numFmtId="(\d+)"', table)
    assert sorted(codes[int(i)] for i in used) == sorted(codes.values())
    assert codes[int(used[0])].startswith('"$"') or "$" in codes[int(used[0])]
    assert codes[int(used[1])] == "#,##0.0 &quot;u&quot;"
    assert after["xl/styles.xml"] == data["xl/styles.xml"]


def test_a_cell_in_the_corner_between_the_old_and_the_new_area_is_left_alone(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": "sum"},
    )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    old = xlpivot.check(path).pivots[0].location
    assert old == "A3:D8"
    wb = openpyxl.load_workbook(path)
    data = wb["Data"]
    data.delete_rows(6, 8)  # only East is left
    data.append(["East", "Q3", "Online", "Widget", 50, 5])  # a new column
    wb["Summary"]["E8"] = "kept"  # below the new pivot, right of the old one
    wb["Summary"]["E8"].font = openpyxl.styles.Font(bold=True)
    wb.save(path)
    before = parts(path)
    report = xlpivot.refresh(path)
    assert report.ok, str(report)
    assert report.pivots[0].after == "A3:E6"
    ws = openpyxl.load_workbook(path)["Summary"]
    assert ws["E8"].value == "kept" and ws["E8"].font.b
    name = sheet_part(path)
    cell = re.search(rb'<c r="E8"[^>]*>.*?</c>', before[name], re.S).group(0)
    assert cell in parts(path)[name]  # the very same cell, as text


def test_a_formula_without_a_saved_result_under_the_pivot_stops_the_refresh(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    wb = openpyxl.load_workbook(path)
    wb["Summary"]["A8"] = "=1+1"  # right under the grand total, where the new region goes
    wb["Data"].append(["Asia", "Q1", "Online", "Widget", 5, 1])
    wb.save(path)  # openpyxl saves the formula without a result
    before = parts(path)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert not report.ok and "grow into cell A8" in " ".join(report.pivots[0].notes)
    assert "a value or a formula" in " ".join(report.pivots[0].notes)
    assert "formula" in " ".join(report.pivots[0].notes)
    assert parts(out) == before


def test_chart_format_helpers_are_bounded_on_bad_input():
    from xlpivot import patch

    many = "".join(
        f'<reference field="{i}" count="1"><x v="0"/></reference>' for i in range(5000, 5300)
    )
    table = (
        '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<chartFormats><chartFormat><pivotArea><references>{many}</references></pivotArea>"
        '</chartFormat></chartFormats><pivotTableStyleInfo name="x"/></pivotTableDefinition>'
    ).encode()
    cache = (
        b'<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<cacheFields count="1"><cacheField name="A"/></cacheFields></pivotCacheDefinition>'
    )
    # fields the cache does not have: the formats do not fit, and nothing loops over them
    assert patch.carry_chart_formats(table, table, cache, cache) is None
    # an opener without a closer is not an element
    assert patch.chart_formats(b"<a>" + b"<chartFormats " * 20000) is None
    assert patch.chart_formats(b"<a/>") is None
