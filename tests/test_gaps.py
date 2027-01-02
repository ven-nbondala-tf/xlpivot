"""Tests for code that the rest of the suite reached only by accident: number and date formats
in the width calculation, file-reading errors, refusals when refreshing odd files, and the MCP
server's start-up."""

import datetime as dt
import decimal
import importlib

import openpyxl
import pytest
from test_check import make, rewrite

import xlpivot
from xlpivot import dates, selection, sources
from xlpivot import widths as autofit
from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

DAY = dt.date(2026, 3, 5)  # a Thursday
CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
TABLE = "xl/pivotTables/pivotTable1.xml"


# ---- the text Excel shows, which decides column widths


@pytest.mark.parametrize(
    ("value", "fmt", "text"),
    [
        (5, "0_)", "5)"),
        (5, "*-0", "5"),
        (0, "0;-0;0.0", "0.0"),
        (-5, "0;-0", "-5"),
        (5, "[Red]0", "5"),
        (5, r"\$0", "$5"),
    ],
)
def test_number_formats_with_padding_fill_sections_and_colours(value, fmt, text):
    assert autofit.display_text(value, fmt) == text


@pytest.mark.parametrize(
    ("fmt", "text"),
    [
        ('"Week" yyyy', "Week 2026"),
        ('"Week yyyy', "Week yyyy"),
        ("[$-409]yyyy", "2026"),
        (r"yyyy\-mm", "2026-03"),
        ("d/m/yyyy", "5/3/2026"),
        ("mmmmm", "M"),
        ("ddd", "Thu"),
        ("dddd", "Thursday"),
    ],
)
def test_date_formats_with_text_escapes_month_numbers_and_weekdays(fmt, text):
    assert autofit.display_text(DAY, fmt) == text


def test_general_text_of_booleans_and_other_values():
    assert autofit._general(True) == "TRUE"
    assert autofit._general("x") == "x"
    assert autofit.display_text([1]) == "[1]"


def test_the_widest_text_of_a_column_is_bounded():
    assert autofit.widest_text([("abc", False, 0.0)]) == autofit.MIN_WIDTH
    assert autofit.widest_text([("x" * 200, False, 0.0)]) == autofit.MAX_WIDTH


# ---- date formats in the title of a subtotal row


def test_dates_show_escaped_characters_and_a_p_markers():
    moment = dt.datetime(2026, 3, 5, 15, 0)
    assert dates.format_date(moment, r"yyyy\-mm") == "2026-03"
    assert dates.format_date(moment, "h A/P") == "3 P"
    assert dates.format_date(dt.datetime(2026, 3, 5, 9, 0), "h a/p") == "9 a"


def test_a_date_format_it_cannot_reproduce_is_refused():
    with pytest.raises(UnsupportedPivotFeature, match="date format"):
        dates.format_date(dt.datetime(2026, 3, 5), "yyyy ~ mm")


# ---- how choices read as text, and the order of the items listed in a message


def test_items_read_as_people_write_them():
    assert selection.item_text(5.0) == "5"
    assert selection.item_text(decimal.Decimal("7")) == "7"
    assert selection.item_text(dt.datetime(2026, 1, 2, 3, 4)) == "2026-01-02 03:04:00"
    assert selection.item_text(dt.datetime(2026, 1, 2)) == "2026-01-02"
    assert selection.item_text(None) == "(blank)"


def test_an_unknown_item_lists_numbers_text_and_blanks_in_order():
    with pytest.raises(PivotValidationError) as raised:
        selection.find_item("F", ["b", 2, None, "A", 1.5], "zzz")
    assert "Items found: 1.5, 2, A, b, (blank)." in str(raised.value)


# ---- reading files


def test_a_sheet_option_on_a_csv_is_refused(tmp_path):
    (tmp_path / "d.csv").write_text("A,B\n1,2\n")
    with pytest.raises(PivotValidationError, match="--sheet applies to .xlsx files only"):
        sources.read_file(tmp_path / "d.csv", sheet="S")


def test_an_empty_csv_is_refused(tmp_path):
    (tmp_path / "e.csv").write_text("")
    with pytest.raises(PivotValidationError, match="is empty"):
        sources.read_file(tmp_path / "e.csv")


def test_an_impossible_date_in_a_csv_is_refused(tmp_path):
    (tmp_path / "d.csv").write_text("Day,N\n2026-02-30,1\n")
    with pytest.raises(PivotValidationError, match="not a real date"):
        sources.read_file(tmp_path / "d.csv", parse_dates=["Day"])


def test_an_empty_sheet_is_refused(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "Empty"
    wb.save(tmp_path / "e.xlsx")
    with pytest.raises(PivotValidationError, match="is empty"):
        sources.read_file(tmp_path / "e.xlsx")


def test_too_many_rows_in_a_sheet_are_refused(tmp_path, monkeypatch):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["A"])
    for i in range(5):
        ws.append([i])
    wb.save(tmp_path / "r.xlsx")
    monkeypatch.setattr(sources, "EXCEL_MAX_ROWS", 4)
    with pytest.raises(PivotValidationError):
        sources.read_file(tmp_path / "r.xlsx")


# ---- grouped dates


def test_group_dates_needs_a_list_of_levels():
    from xlpivot.grouping import check_levels

    with pytest.raises(PivotValidationError, match="must name the levels"):
        check_levels("Date", "years")


def test_a_source_column_named_like_a_date_level_is_refused():
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Date", "Years (Date)", "N"])
    data.append([dt.datetime(2026, 1, 1), 1, 5])
    with pytest.raises(PivotValidationError, match="already has a field called"):
        xlpivot.add(
            data, target=wb.create_sheet("S")["A3"], name="P", rows=["Date"], values={"N": "sum"},
            group_dates={"Date": ["years"]},
        )  # fmt: skip


# ---- refreshing files that are not what xlpivot wrote


def test_a_pivot_whose_source_is_not_a_worksheet_is_not_refreshed(tmp_path):
    path = make(tmp_path)
    rewrite(path, CACHE, 'type="worksheet"', 'type="external"')
    item = xlpivot.refresh(path).pivots[0]
    assert item.status == "not refreshed" and "not a worksheet range" in " ".join(item.notes)


def test_a_pivot_whose_source_is_in_another_file_is_not_refreshed(tmp_path):
    path = make(tmp_path)
    rewrite(path, CACHE, "<worksheetSource ", '<worksheetSource r:id="rId9" ')
    item = xlpivot.refresh(path).pivots[0]
    assert item.status == "not refreshed"


def test_a_pivot_whose_source_sheet_is_gone_says_so(tmp_path):
    path = make(tmp_path)
    rewrite(path, CACHE, 'sheet="Data"', 'sheet="Gone"')
    item = xlpivot.refresh(path).pivots[0]
    assert "Gone" in " ".join(item.notes)


def test_a_pivot_with_an_unreadable_source_range_says_so(tmp_path):
    path = make(tmp_path)
    rewrite(path, CACHE, 'ref="A1:F13"', 'ref="not a range"')
    item = xlpivot.refresh(path).pivots[0]
    assert item.status != "refreshed" and item.notes


def test_a_pivot_with_an_unreadable_location_says_so(tmp_path):
    path = make(tmp_path)
    rewrite(path, TABLE, 'ref="A3:D8"', 'ref="oops"')
    item = xlpivot.refresh(path).pivots[0]
    assert item.status != "refreshed" and item.notes


# ---- the MCP server


def test_the_tool_lists_a_boolean_column_as_boolean(tmp_path):
    from xlpivot.mcp_server import Workspace

    wb = openpyxl.Workbook()
    wb.active.append(["Paid", "N"])
    wb.active.append([True, 1])
    wb.active.append([False, 2])
    wb.save(tmp_path / "b.xlsx")
    out = Workspace(tmp_path).describe_source("b.xlsx")
    assert any(c.get("type") == "boolean" or "boolean" in str(c) for c in out["columns"])


def test_the_tool_hides_items(tmp_path):
    from xlpivot.mcp_server import Workspace

    (tmp_path / "d.csv").write_text("Entity,N\nUS,1\nUK,2\nDE,3\n")
    out = Workspace(tmp_path).build_pivot(
        "d.csv", "o.xlsx", rows=["Entity"], values=["N:sum"], hide_items={"Entity": ["DE"]}
    )
    assert out["status"] == "current"
    labels = [
        r[0].value for r in openpyxl.load_workbook(tmp_path / "o.xlsx")["Summary"].iter_rows()
    ]
    assert "DE" not in labels


def test_the_server_needs_the_mcp_package(tmp_path, monkeypatch):
    from xlpivot import mcp_server

    def missing(name, *args):
        if name.startswith("mcp."):
            raise ImportError(name)
        return importlib.import_module(name, *args)

    monkeypatch.setattr(mcp_server.importlib, "import_module", missing)
    with pytest.raises(PivotValidationError, match="needs the MCP package"):
        mcp_server.create_server(str(tmp_path))


def test_a_single_chosen_date_is_a_date_in_the_filter_cell(tmp_path):
    """Excel shows the chosen date as a date, and after its refresh the cell holds the serial."""
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Due", "N", "Who"])
    for day, n in ((dt.datetime(2026, 1, 1), 1), (dt.datetime(2026, 1, 2), 2)):
        data.append([day, n, "a"])
        data.cell(data.max_row, 1).number_format = "yyyy-mm-dd"
    xlpivot.add(
        data, target=wb.create_sheet("S")["A4"], name="P", rows=["Who"], filters=["Due"],
        values={"N": "sum"}, filter_values={"Due": dt.datetime(2026, 1, 2)},
    )  # fmt: skip
    cell = wb["S"]["B2"]
    assert cell.value == dt.datetime(2026, 1, 2) and cell.number_format == "yyyy-mm-dd"
    path = tmp_path / "d.xlsx"
    wb.save(path)
    assert xlpivot.check(path).pivots[0].status == "current"
