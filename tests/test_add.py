"""Validation, sources, cache sharing and what a saved file looks like."""

import datetime as dt
import io
import zipfile

import openpyxl
import pytest
from helpers import as_table, workbook
from openpyxl.worksheet.table import Table

import xlpivot
from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature


def add(wb, source=None, target="A3", **kw):
    kw.setdefault("name", "P")
    kw.setdefault("rows", ["Region"])
    kw.setdefault("values", {"Revenue": "sum"})
    return xlpivot.add(source or wb["Data"], target=wb["Summary"][target], **kw)


def test_unknown_field():
    with pytest.raises(PivotValidationError, match="no field 'Nope'"):
        add(workbook(), rows=["Nope"])


def test_overlap_with_source():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="overlap its source"):
        xlpivot.add(
            wb["Data"],
            target=wb["Data"]["B2"],
            rows=["Region"],
            values={"Revenue": "sum"},
            name="P",
        )


def test_overlap_with_other_pivot():
    wb = workbook()
    add(wb)
    with pytest.raises(PivotValidationError, match="overlap the pivot 'P'"):
        add(wb, target="B5", name="Q")


def test_duplicate_name():
    wb = workbook()
    add(wb)
    with pytest.raises(PivotValidationError, match="already has a pivot named"):
        add(wb, target="H3", name="p")


def test_target_cells_must_be_empty():
    wb = workbook()
    wb["Summary"]["A5"] = "note"
    with pytest.raises(PivotValidationError, match="A5"):
        add(wb)


def test_failed_add_writes_nothing():
    wb = workbook()
    with pytest.raises(PivotValidationError):
        add(wb, rows=["Nope"])
    assert wb["Summary"]["A3"].value is None
    assert wb["Summary"]._pivots == []


def test_target_must_be_a_cell():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="target must be a cell"):
        xlpivot.add(wb["Data"], target=3, rows=["Region"], values={"Revenue": "sum"}, name="P")


def test_target_as_text():
    wb = workbook()
    xlpivot.add(
        wb["Data"], target="Summary!B2", rows=["Region"], values={"Revenue": "sum"}, name="P"
    )
    assert wb["Summary"]["B2"].value == "Row Labels"


def test_text_target_needs_a_worksheet_source():
    wb = workbook()
    as_table(wb)
    with pytest.raises(PivotValidationError, match="as a cell"):
        xlpivot.add(
            "SalesTable", target="Summary!A3", rows=["Region"], values={"Revenue": "sum"}, name="P"
        )


def test_table_source_and_cache_source():
    wb = workbook()
    as_table(wb)
    add(wb, source="SalesTable")
    buf = io.BytesIO()
    wb.save(buf)
    cache = zipfile.ZipFile(buf).read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
    assert '<worksheetSource name="SalesTable"/>' in cache


def test_explicit_range_forms():
    wb = workbook()
    add(wb, source=(wb["Data"], "A1:F13"))
    add(wb, source="Data!$A$1:$F$13", target="E3", name="Q")
    assert wb["Summary"]["B7"].value == 1770
    assert wb["Summary"]["F7"].value == 1770


def test_explicit_range_limits_the_rows():
    wb = workbook()
    add(wb, source=(wb["Data"], "A1:F6"))
    cells = [[c.value for c in row] for row in wb["Summary"]["A4:B6"]]
    assert cells == [["East", 570], ["West", 300], ["Grand Total", 870]]


@pytest.mark.parametrize("source", ["Data!oops", "Nowhere!A1:B2", "NoTable", 42])
def test_bad_sources(source):
    wb = workbook()
    with pytest.raises(PivotValidationError):
        add(wb, source=source)


def test_unknown_sheet_text_source():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="no sheet"):
        add(wb, source="Nowhere!A1:B2")


def test_table_with_totals_row_is_trimmed():
    wb = workbook()
    ws = wb["Data"]
    ws.append(["Total", None, None, None, 9999, None])
    from openpyxl.worksheet.table import Table

    table = Table(displayName="SalesTable", ref="A1:F14")
    table.totalsRowCount = 1
    ws.add_table(table)
    add(wb, source="SalesTable")
    assert wb["Summary"]["B7"].value == 1770


def test_sheet_with_no_data():
    wb = openpyxl.Workbook()
    wb.active.title = "Data"
    wb.create_sheet("Summary")
    with pytest.raises(PivotValidationError, match="no data rows"):
        add(wb)


def test_header_must_be_text():
    wb = workbook(head=["Region", 2024, "Channel", "Product", "Revenue", "Units"])
    with pytest.raises(PivotValidationError, match="must be text"):
        add(wb)


def test_duplicate_headers():
    wb = workbook(head=["Region", "region", "Channel", "Product", "Revenue", "Units"])
    with pytest.raises(PivotValidationError, match="same"):
        add(wb)


def test_empty_source_row():
    wb = workbook()
    wb["Data"].insert_rows(5)
    with pytest.raises(PivotValidationError, match="Row 5"):
        add(wb)


def test_range_without_data_rows():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="at least one data row"):
        add(wb, source=(wb["Data"], "A1:F1"))


@pytest.mark.parametrize(
    ("value", "text"),
    [
        ("=1+1", "formulas"),
        (True, "true/false values mixed with other values"),
        ("x" * 300, "longer than 255"),
        (dt.time(1, 2), "time or duration"),
        (dt.timedelta(1), "time or duration"),
        ("#N/A", None),
    ],
)
def test_source_values_xlpivot_will_not_cache(value, text):
    wb = workbook()
    wb["Data"]["D3"] = value
    if value == "#N/A":
        wb["Data"]["D3"].data_type = "e"
        text = "error values"
    with pytest.raises(UnsupportedPivotFeature, match=text):
        add(wb)


def test_control_character_in_source():
    wb = workbook()
    wb["Data"]["D3"]._value = "a\x01b"  # openpyxl refuses to set this through the public API
    wb["Data"]["D3"].data_type = "s"
    with pytest.raises(PivotValidationError, match="control character"):
        add(wb)


def test_infinite_number_in_source():
    wb = workbook()
    wb["Data"]["E3"] = float("inf")
    with pytest.raises(PivotValidationError, match="finite"):
        add(wb)


def test_dates_in_a_plain_column_are_cached():
    wb = workbook()
    for i, row in enumerate(wb["Data"].iter_rows(min_row=2, min_col=2, max_col=2), start=0):
        row[0].value = dt.date(2024, 1, 1) + dt.timedelta(days=i)
    wb["Data"]["B3"].value = None
    add(wb)
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
    assert 'containsDate="1"' in cache and 'minDate="2024-01-01T00:00:00"' in cache
    assert 'numFmtId="164"' in cache  # the date format id in this workbook
    assert '<d v="2024-01-12T00:00:00"/>' not in cache
    assert '<d v="2024-01-12T00:00:00"/>' in z.read("xl/pivotCache/pivotCacheRecords1.xml").decode()


def test_dates_are_accepted_on_every_axis():
    wb = workbook()
    for row in wb["Data"].iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].value = dt.datetime(2024, 1, 1)
    add(wb, rows=["Region"], columns=["Quarter"])
    add(wb, rows=["Region"], filters=["Quarter"], name="Q", target="H4")


def test_date_as_value_is_refused():
    wb = workbook()
    for row in wb["Data"].iter_rows(min_row=2, min_col=5, max_col=5):
        row[0].value = dt.datetime(2024, 1, 1)
    with pytest.raises(UnsupportedPivotFeature, match="date field as a value"):
        add(wb, values={"Revenue": "max"})


def test_dates_mixed_with_text_are_refused():
    wb = workbook()
    wb["Data"]["B2"].value = dt.datetime(2024, 1, 1)
    with pytest.raises(UnsupportedPivotFeature, match="dates mixed"):
        add(wb)


def test_second_pivot_on_changed_source_is_refused():
    wb = workbook()
    add(wb)
    wb["Data"]["E2"] = 5
    with pytest.raises(PivotValidationError, match="changed between"):
        add(wb, target="H3", name="Q")


def test_shared_cache_numbers_ids():
    wb = workbook()
    add(wb)
    add(wb, target="E3", name="Q", rows=["Quarter"])
    pivots = wb["Summary"]._pivots
    assert pivots[0].cache is pivots[1].cache


def test_different_sources_get_different_caches():
    wb = workbook()
    add(wb)
    add(wb, source=(wb["Data"], "A1:F5"), target="E3", name="Q")
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    assert z.read("xl/workbook.xml").decode().count("<pivotCache ") == 2
    assert "pivotCacheDefinition2.xml" in " ".join(z.namelist())


def test_refresh_on_open_flag():
    wb = workbook()
    add(wb, refresh_on_open=True)
    buf = io.BytesIO()
    wb.save(buf)
    assert (
        'refreshOnLoad="1"'
        in zipfile.ZipFile(buf).read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
    )


def test_style_is_written():
    wb = workbook()
    add(wb, style="PivotStyleMedium9")
    buf = io.BytesIO()
    wb.save(buf)
    assert (
        'name="PivotStyleMedium9"'
        in zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    )


def test_text_is_escaped():
    wb = workbook(rows=[['a "q" <b> & c\nd', 1]], head=["Key", "Revenue"])
    add(wb, rows=["Key"], name='N"&<')
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
    assert 'v="a &quot;q&quot; &lt;b&gt; &amp; c&#10;d"' in cache
    assert 'name="N&quot;&amp;&lt;"' in z.read("xl/pivotTables/pivotTable1.xml").decode()


def test_saved_file_loads_and_resaves_in_openpyxl(tmp_path):
    wb = workbook()
    add(wb, columns=["Quarter"])
    path = tmp_path / "a.xlsx"
    xlpivot.save(wb, path)
    again = openpyxl.load_workbook(path)
    assert len(again["Summary"]._pivots) == 1
    again.save(tmp_path / "b.xlsx")
    z = zipfile.ZipFile(tmp_path / "b.xlsx")
    assert "xl/pivotTables/pivotTable1.xml" in z.namelist()
    assert xlpivot.check(tmp_path / "b.xlsx").ok


def test_new_pivot_next_to_a_loaded_one(tmp_path):
    wb = workbook()
    add(wb)
    wb.save(tmp_path / "a.xlsx")
    again = openpyxl.load_workbook(tmp_path / "a.xlsx")
    with pytest.raises(PivotValidationError, match="overlap the pivot"):
        xlpivot.add(
            again["Data"],
            target=again["Summary"]["A4"],
            rows=["Region"],
            values={"Revenue": "sum"},
            name="Other",
        )
    with pytest.raises(PivotValidationError, match="already has a pivot named"):
        xlpivot.add(
            again["Data"],
            target=again["Summary"]["H3"],
            rows=["Region"],
            values={"Revenue": "sum"},
            name="P",
        )
    xlpivot.add(
        again["Data"],
        target=again["Summary"]["H3"],
        rows=["Region"],
        values={"Revenue": "sum"},
        name="Other",
    )
    again.save(tmp_path / "b.xlsx")
    assert len(xlpivot.check(tmp_path / "b.xlsx").pivots) == 2


def test_pivot_too_close_to_the_sheet_edge():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="does not fit"):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A1048575"],
            rows=["Region"],
            values={"Revenue": "sum"},
            name="P",
        )


def test_text_that_differs_only_in_case_is_one_item():
    wb = workbook()
    wb["Data"]["A3"].value = "east"
    wb["Data"]["A4"].value = "EAST"
    add(wb)
    ws = wb["Summary"]
    labels = [ws.cell(r, 1).value for r in range(4, 8)]
    assert labels == ["East", "North", "West", "Grand Total"]
    assert ws["B4"].value == 570  # all four East rows, as Excel groups them


def test_pivot_over_an_excel_table_is_refused():
    wb = workbook()
    ws = wb["Summary"]
    ws.append(["A", "B"])
    ws.append([1, 2])
    ws.add_table(Table(displayName="Notes", ref="A1:B2"))
    with pytest.raises(PivotValidationError, match="Excel table 'Notes'"):
        add(wb, target="B2")


def test_pivot_over_merged_cells_is_refused():
    wb = workbook()
    wb["Summary"].merge_cells("A3:B3")
    with pytest.raises(PivotValidationError, match="merged cells A3:B3"):
        add(wb)


def test_values_as_a_list_allow_two_aggregations_of_one_field():
    wb = workbook()
    add(wb, values=[("Revenue", "sum"), ("Revenue", "count")])
    ws = wb["Summary"]
    assert [c.value for c in ws[3]][:3] == ["Row Labels", "Sum of Revenue", "Count of Revenue"]
    assert [c.value for c in ws[4]][:3] == ["East", 570, 4]


def test_same_value_twice_is_refused():
    with pytest.raises(PivotValidationError, match="twice"):
        add(workbook(), values=[("Revenue", "sum"), ("Revenue", "sum")])


@pytest.mark.parametrize("bad", ["sum", 5, [("Revenue",)], [["Revenue", "sum", "x", "y"]]])
def test_values_of_the_wrong_shape_are_refused(bad):
    with pytest.raises(PivotValidationError, match="values must be"):
        add(workbook(), values=bad)


def test_pivot_name_must_be_text_without_control_characters():
    with pytest.raises(PivotValidationError, match="must be text"):
        add(workbook(), name=5)
    with pytest.raises(PivotValidationError, match="control character"):
        add(workbook(), name="P\x02")


def test_text_targets():
    wb = workbook()
    data = wb["Data"]
    with pytest.raises(PivotValidationError, match="Cannot create the sheet"):
        xlpivot.add(
            data, target="Bad/Name!A3", rows=["Region"], values={"Revenue": "sum"}, name="P"
        )
    assert "Bad/Name" not in wb.sheetnames
    with pytest.raises(PivotValidationError, match="single cell"):
        xlpivot.add(
            data, target="Summary!A3:B4", rows=["Region"], values={"Revenue": "sum"}, name="P"
        )
    with pytest.raises(PivotValidationError, match="create_sheet"):
        xlpivot.add(
            "Data!A1:F13", target="Summary!A3", rows=["Region"], values={"Revenue": "sum"}, name="P"
        )
    xlpivot.add(
        (data, "A1:F13"), target="Summary!A3", rows=["Region"], values={"Revenue": "sum"}, name="P"
    )
    assert wb["Summary"]["A3"].value == "Row Labels"


def test_sheet_name_with_a_quote_in_a_text_target():
    wb = workbook()
    wb.create_sheet("Bob's")
    xlpivot.add(
        wb["Data"], target="'Bob''s'!B2", rows=["Region"], values={"Revenue": "sum"}, name="P"
    )
    assert wb["Bob's"]["B2"].value == "Row Labels"


def test_formatting_below_the_data_does_not_extend_the_source():
    wb = workbook()
    for r in range(14, 20):
        for c in range(1, 8):
            wb["Data"].cell(r, c).number_format = "0.00"
    info = add(wb)
    assert info.location == "A3:B7"


def test_a_refused_request_leaves_the_workbook_formats_alone():
    wb = workbook()
    wb["Data"]["B2"].value = dt.datetime(2024, 1, 1)
    wb["Data"]["B2"].number_format = "d mmm yyyy"
    before = list(wb._number_formats)
    with pytest.raises(UnsupportedPivotFeature):
        add(wb, rows=["Region"], columns=["Quarter"], name="P")
    assert list(wb._number_formats) == before


def test_trimming_the_source_does_not_create_cells():
    wb = workbook()
    data = wb["Data"]
    data["Z5000"].number_format = "0.00"  # formatting far away makes the used range huge
    before = len(data._cells)
    add(wb)
    assert len(data._cells) == before


def test_labels_that_look_like_formulas_stay_text(tmp_path):
    wb = workbook()
    wb["Data"]["A2"].value = "=1+1"
    wb["Data"]["A2"].data_type = "s"
    wb["Data"]["C2"].value = "=SUM(A1)"
    wb["Data"]["C2"].data_type = "s"
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A4"],
        rows=["Region"],
        values={"Revenue": "sum"},
        filters=["Channel"],
        name="P",
    )
    for sheet in wb["Summary"].iter_rows():
        for c in sheet:
            if isinstance(c.value, str) and c.value.startswith("="):
                assert c.data_type == "s", c.coordinate
    path = tmp_path / "f.xlsx"
    wb.save(path)
    back = openpyxl.load_workbook(path)
    assert not any(c.data_type == "f" for row in back["Summary"].iter_rows() for c in row)


def test_a_text_target_creates_a_missing_sheet_after_the_source_sheet():
    wb = workbook()
    wb.create_sheet("Notes")
    data = wb["Data"]
    names = wb.sheetnames
    assert "Report" not in names
    xlpivot.add(data, target="Report!B2", rows=["Region"], values={"Revenue": "sum"}, name="P")
    assert wb.sheetnames.index("Report") == names.index("Data") + 1
    assert wb["Report"]["B2"].value == "Row Labels"
    # An existing sheet is used as it is, and a quoted name works too
    xlpivot.add(data, target="'Report'!F2", rows=["Product"], values={"Revenue": "sum"}, name="Q")
    assert wb.sheetnames.count("Report") == 1


def test_a_bad_cell_in_a_text_target_creates_no_sheet():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="single cell"):
        xlpivot.add(
            wb["Data"], target="Fresh!A3:B4", rows=["Region"], values={"Revenue": "sum"}, name="P"
        )
    assert "Fresh" not in wb.sheetnames


def test_a_target_that_is_not_a_cell_says_how_to_create_the_sheet():
    with pytest.raises(PivotValidationError, match=r"wb\.create_sheet"):
        xlpivot.add(
            workbook()["Data"], target=5, rows=["Region"], values={"Revenue": "sum"}, name="P"
        )


def test_a_refused_request_does_not_leave_the_new_sheet_behind():
    wb = workbook()
    before = list(wb.sheetnames)
    with pytest.raises(PivotValidationError, match="NoSuchField"):
        xlpivot.add(
            wb["Data"], target="New2!A3", name="P", rows=["NoSuchField"], values={"Revenue": "sum"}
        )
    assert wb.sheetnames == before


@pytest.mark.parametrize("cell", ["ZZZ9999999", "A0", "XFE1", "A1048577"])
def test_a_cell_outside_the_sheet_is_a_validation_error_and_creates_no_sheet(cell):
    wb = workbook()
    before = list(wb.sheetnames)
    with pytest.raises(PivotValidationError, match="outside the sheet"):
        xlpivot.add(
            wb["Data"], target=f"New!{cell}", name="P", rows=["Region"], values={"Revenue": "sum"}
        )
    assert wb.sheetnames == before


def test_the_new_sheet_stays_when_the_request_works():
    wb = workbook()
    xlpivot.add(wb["Data"], target="New!A3", name="P", rows=["Region"], values={"Revenue": "sum"})
    assert wb.sheetnames.index("New") == wb.sheetnames.index("Data") + 1
