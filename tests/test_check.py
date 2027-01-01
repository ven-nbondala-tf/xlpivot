import io
import zipfile

import openpyxl
import pytest
from helpers import as_table, workbook

import xlpivot
from xlpivot.errors import PivotValidationError


def make(tmp_path, build=None, name="a.xlsx"):
    wb = workbook()
    if build:
        build(wb)
    else:
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A3"],
            rows=["Region"],
            columns=["Quarter"],
            values={"Revenue": "sum"},
            name="P",
        )
    path = tmp_path / name
    wb.save(path)
    return path


def rewrite(path, part, old, new):
    src = zipfile.ZipFile(path)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == part:
                text = data.decode()
                assert old in text
                data = text.replace(old, new).encode()
            dst.writestr(item, data)
    path.write_bytes(out.getvalue())


def test_fresh_file_is_current(tmp_path):
    report = xlpivot.check(make(tmp_path))
    assert report.ok
    (p,) = report.pivots
    assert (p.name, p.sheet, p.location, p.status) == ("P", "Summary", "A3:D8", "current")
    assert p.source == "Data!A1:F13"
    assert "current" in str(report)


def test_changed_source_makes_it_stale(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["E2"] = 999
    wb.save(path)
    report = xlpivot.check(path)
    assert not report.ok
    assert report.pivots[0].status == "stale"
    assert any("B5" in d for d in report.pivots[0].differences)


def test_edited_pivot_cell_makes_it_stale(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Summary"]["B5"] = 1
    wb.save(path)
    assert xlpivot.check(path).pivots[0].differences[0].startswith("B5: stored 1")


def test_many_differences_are_summarised(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    for r in range(2, 14):
        wb["Data"].cell(r, 5).value = 1
    wb.save(path)
    text = str(xlpivot.check(path))
    assert "stale" in text and "more differences" in text


def test_pivot_without_stored_values(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    for row in wb["Summary"]["A3:D8"]:
        for cell in row:
            cell.value = None
    wb.save(path)
    (p,) = xlpivot.check(path).pivots
    assert p.status == "stale"
    assert "hold no values" in p.notes[0]


def test_removed_field_is_stale(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["A1"] = "Area"
    wb.save(path)
    (p,) = xlpivot.check(path).pivots
    assert p.status == "stale"
    assert "Region" in p.notes[0]


def test_file_without_pivots(tmp_path):
    path = tmp_path / "plain.xlsx"
    workbook().save(path)
    report = xlpivot.check(path)
    assert report.pivots == [] and report.ok
    assert "no pivot tables" in str(report)


def test_table_source_is_checked(tmp_path):
    def build(wb):
        as_table(wb)
        xlpivot.add(
            "SalesTable",
            target=wb["Summary"]["A3"],
            rows=["Region"],
            values={"Revenue": "sum"},
            name="P",
        )

    report = xlpivot.check(make(tmp_path, build))
    assert report.pivots[0].source == "table SalesTable"
    assert report.ok


def test_two_pivots(tmp_path):
    def build(wb):
        for target, name in (("A3", "P"), ("H3", "Q")):
            xlpivot.add(
                wb["Data"],
                target=wb["Summary"][target],
                rows=["Region"],
                values={"Units": "sum"},
                name=name,
            )

    assert [p.name for p in xlpivot.check(make(tmp_path, build)).pivots] == ["P", "Q"]


@pytest.mark.parametrize(
    ("part", "old", "new", "reason"),
    [
        (
            "xl/pivotTables/pivotTable1.xml",
            '<rowFields count="1"><field x="0"/>',
            (
                '<rowFields count="7"><field x="0"/><field x="3"/><field x="1"/>'
                '<field x="2"/><field x="4"/><field x="5"/><field x="6"/>'
            ),
            "more than 6 row",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'fld="4" baseField',
            'fld="4" subtotal="stdDev" baseField',
            "stdDev",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'baseField="0" baseItem="0"/>',
            'baseField="0" baseItem="0" showDataAs="runTotal"/>',
            "running total",
        ),
        (
            "xl/pivotCache/pivotCacheDefinition1.xml",
            '<cacheField name="Revenue"',
            '<cacheField formula="1+1" name="Revenue"',
            "calculated fields",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'dataCaption="Values"',
            'dataCaption="Values" grandTotalCaption="Area"',
            "header was renamed",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            '<pivotField axis="axisRow" showAll="0">',
            '<pivotField axis="axisRow" compact="0" outline="0" showAll="0">',
            "different layout from the table",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            '<pivotField axis="axisRow" showAll="0">',
            '<pivotField axis="axisRow" sortType="descending" showAll="0">',
            "different order",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'dataCaption="Values"',
            'dataCaption="Values" dataOnRows="1"',
            "values_on_rows",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            '<rowFields count="1"><field x="0"/>',
            '<rowFields count="2"><field x="0"/><field x="-2"/>',
            "values_on_rows",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'dataCaption="Values"',
            'dataCaption="Values" grandTotalCaption="All"',
            "header was renamed",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'dataCaption="Values"',
            'dataCaption="Values" missingCaption="-"',
            "header was renamed",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            'dataCaption="Values"',
            'dataCaption="Values" errorCaption="n/a"',
            "header was renamed",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            '<item x="0"/><item x="2"/><item x="1"/>',
            '<item x="1"/><item x="2"/><item x="0"/>',
            "different order",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            '<item x="0"/><item x="2"/><item x="1"/>',
            '<item n="Eastern" x="0"/><item x="2"/><item x="1"/>',
            "renamed",
        ),
        (
            "xl/pivotCache/pivotCacheDefinition1.xml",
            'type="worksheet"',
            'type="external"',
            "not a worksheet",
        ),
    ],
)
def test_layouts_it_cannot_calculate_are_not_checked(tmp_path, part, old, new, reason):
    path = make(tmp_path)
    rewrite(path, part, old, new)
    (p,) = xlpivot.check(path).pivots
    assert p.status == "not checked"
    assert reason in p.notes[0]
    assert not xlpivot.check(path).ok


def test_a_filter_with_one_item_selected_is_checked_against_the_data(tmp_path):
    def build(wb):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A3"],
            rows=["Region"],
            filters=["Channel"],
            values={"Revenue": "sum"},
            name="P",
            filter_values={"Channel": "Online"},
        )

    path = make(tmp_path, build)
    assert xlpivot.check(path).ok
    rewrite(
        path,
        "xl/pivotTables/pivotTable1.xml",
        '<pageField fld="2" item="0" hier="-1"/>',
        '<pageField fld="2" item="1" hier="-1"/>',
    )
    assert xlpivot.check(path).pivots[0].status == "stale"


def test_source_with_formula_and_no_saved_result_is_not_checked(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["E2"] = "=50+50"
    wb.save(path)
    (p,) = xlpivot.check(path).pivots
    assert "formulas" in p.notes[0]


def test_source_from_another_file_is_not_checked(tmp_path):
    path = make(tmp_path)
    rewrite(
        path,
        "xl/pivotCache/pivotCacheDefinition1.xml",
        '<worksheetSource ref="A1:F13"',
        '<worksheetSource r:id="rId9" ref="A1:F13"',
    )
    assert "another file" in xlpivot.check(path).pivots[0].notes[0]


def test_missing_source_sheet_is_stale(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Data"].title = "Renamed"
    wb.save(path)
    (p,) = xlpivot.check(path).pivots
    assert p.status == "stale"
    assert "missing" in p.notes[0]


def test_numbers_are_compared_with_a_tolerance(tmp_path):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Summary"]["B5"] = 250.0000000001
    wb.save(path)
    assert xlpivot.check(path).ok


def test_a_file_that_unpacks_to_too_much_is_not_checked(tmp_path, monkeypatch):
    import sys

    check_module = sys.modules["xlpivot.check"]
    path = make(tmp_path)
    monkeypatch.setattr(check_module, "MAX_UNPACKED", 100)
    with pytest.raises(PivotValidationError, match="2 GB"):
        xlpivot.check(path)


def test_a_part_that_unpacks_to_more_than_it_declares_is_stopped(tmp_path, monkeypatch):
    import sys

    path = make(tmp_path)
    check_module = sys.modules["xlpivot.check"]
    monkeypatch.setattr(check_module, "MAX_PART", 50)
    # The declared total is small enough, but one real part is larger than the part limit.
    with pytest.raises(PivotValidationError, match="2 GB"):
        xlpivot.check(path)


def test_two_parts_with_one_name_are_refused(tmp_path):
    path = make(tmp_path)
    with zipfile.ZipFile(path, "a") as z, pytest.warns(UserWarning):
        z.writestr("xl/workbook.xml", "<x/>")
    with pytest.raises(PivotValidationError, match="same name"):
        xlpivot.check(path)


def test_a_part_with_an_unusual_compression_method_is_refused(tmp_path):
    path = make(tmp_path)
    with zipfile.ZipFile(path, "a", compression=zipfile.ZIP_LZMA) as z:
        z.writestr("xl/extra.bin", b"0" * 1000)
    with pytest.raises(PivotValidationError, match="compression method"):
        xlpivot.check(path)


def test_resaving_with_openpyxl_loses_repeated_labels_and_check_says_so(tmp_path):
    import openpyxl

    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=["Region", "Product"],
        values={"Revenue": "sum"},
        layout="tabular",
        repeat_item_labels=True,
    )
    path = tmp_path / "a.xlsx"
    wb.save(path)
    assert xlpivot.check(path).ok
    again = openpyxl.load_workbook(path)
    again.save(path)
    report = xlpivot.check(path)
    only = report.pivots[0]
    assert only.status == "not checked"
    assert "repeated item labels were removed" in " ".join(only.notes)


def test_a_file_that_hides_an_item_but_still_shows_it_is_out_of_date(tmp_path):
    path = make(tmp_path)
    rewrite(path, "xl/pivotTables/pivotTable1.xml", '<item x="0"/>', '<item h="1" x="0"/>')
    (p,) = xlpivot.check(path).pivots
    assert p.status == "stale"
