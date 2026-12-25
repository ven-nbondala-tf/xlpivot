"""The numbers and labels xlpivot puts into the cells."""

import pytest
from helpers import BASE, HEAD, blanks, workbook

import xlpivot
from xlpivot.errors import PivotValidationError


def grid(ws, ref):
    return [[c.value for c in row] for row in ws[ref]]


def add(wb, **kw):
    kw.setdefault("name", "P")
    kw.setdefault("rows", ["Region"])
    kw.setdefault("values", {"Revenue": "sum"})
    return xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], **kw)


def test_rows_and_total():
    wb = workbook()
    info = add(wb)
    assert info.location == "A3:B7"
    assert grid(wb["Summary"], "A3:B7") == [
        ["Row Labels", "Sum of Revenue"],
        ["East", 570],
        ["North", 400],
        ["West", 800],
        ["Grand Total", 1770],
    ]


def test_columns_layout():
    wb = workbook()
    add(wb, columns=["Quarter"])
    assert grid(wb["Summary"], "A3:D8") == [
        ["Sum of Revenue", "Column Labels", None, None],
        ["Row Labels", "Q1", "Q2", "Grand Total"],
        ["East", 250, 320, 570],
        ["North", 150, 250, 400],
        ["West", 380, 420, 800],
        ["Grand Total", 780, 990, 1770],
    ]


def test_grand_totals_off():
    wb = workbook()
    info = add(wb, columns=["Quarter"], grand_total_row=False, grand_total_column=False)
    assert info.location == "A3:C7"
    assert grid(wb["Summary"], "A3:C7")[3] == ["North", 150, 250]


def test_filter_cells_above_the_pivot():
    wb = workbook()
    wb2 = wb["Summary"]
    xlpivot.add(
        wb["Data"],
        target=wb2["A5"],
        rows=["Region"],
        filters=["Channel"],
        values={"Revenue": "sum"},
        name="P",
    )
    assert grid(wb2, "A3:B3") == [["Channel", "(All)"]]


def test_filter_needs_room():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="row 3 or lower"):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A2"],
            rows=["Region"],
            filters=["Channel"],
            values={"Revenue": "sum"},
            name="P",
        )


def test_blank_is_last_and_labelled():
    wb = workbook(blanks())
    add(wb)
    assert [r[0] for r in grid(wb["Summary"], "A4:A8")] == [
        "East",
        "North",
        "West",
        "(blank)",
        "Grand Total",
    ]
    assert [r[0] for r in grid(wb["Summary"], "B4:B8")] == [420, 340, 550, 150, 1460]


def test_item_order_numbers_then_text_without_case():
    rows = [["b", 1], ["B", 2], ["A", 3], [10, 4], [2, 5], ["a", 6]]
    wb = workbook(rows, ["Key", "Revenue"])
    add(wb, rows=["Key"])
    labels = [r[0] for r in grid(wb["Summary"], "A4:A8")]
    # "b" and "B" are one item in Excel, and so are "A" and "a". The first spelling stays.
    assert labels == [2, 10, "A", "b", "Grand Total"]


@pytest.mark.parametrize(
    ("how", "expect"),
    [("sum", 1770), ("count", 12), ("average", 147.5), ("min", 60), ("max", 300)],
)
def test_aggregations_grand_total(how, expect):
    wb = workbook()
    add(wb, values={"Revenue": how})
    assert wb["Summary"]["B7"].value == expect


def test_average_per_row_is_not_the_average_of_averages():
    rows = [["x", 1], ["x", 1], ["x", 4], ["y", 10]]
    wb = workbook(rows, ["Key", "Revenue"])
    add(wb, rows=["Key"], values={"Revenue": "average"})
    assert [r[0] for r in grid(wb["Summary"], "B4:B6")] == [2, 10, 4.0]


def test_count_ignores_blanks():
    wb = workbook(blanks())
    add(wb, values={"Revenue": "count"})
    assert wb["Summary"]["B8"].value == 10


def test_empty_cross_cell_is_blank():
    rows = [["x", "a", 1], ["y", "b", 2]]
    wb = workbook(rows, ["Key", "Col", "Revenue"])
    add(wb, rows=["Key"], columns=["Col"])
    assert grid(wb["Summary"], "A5:D6") == [["x", 1, None, 1], ["y", None, 2, 2]]


def test_sum_and_count_of_blank_group_are_empty_cells():
    """Excel leaves the cell empty. Confirmed by refreshing a file in Excel 16.110.2."""
    wb = workbook([["x", None], ["y", 5]], ["Key", "Revenue"])
    add(wb, rows=["Key"], values=[("Revenue", "sum"), ("Revenue", "count")])
    ws = wb["Summary"]
    assert [ws["B4"].value, ws["C4"].value] == [None, None]
    assert [ws["B5"].value, ws["C5"].value] == [5, 1]


def test_a_group_with_no_numbers_shows_an_empty_cell_for_every_aggregation():
    for how in ("sum", "count", "average", "min", "max"):
        wb = workbook([["x", None], ["y", 5]], ["Key", "Revenue"])
        add(wb, rows=["Key"], values={"Revenue": how})
        ws = wb["Summary"]
        assert ws["B4"].value is None and ws["B5"].value == (1 if how == "count" else 5), how
        assert ws["B6"].value == (1 if how == "count" else 5), how


def test_floats_keep_their_value():
    wb = workbook([["x", 0.5], ["x", 0.25]], ["Key", "Revenue"])
    add(wb, rows=["Key"])
    assert wb["Summary"]["B4"].value == 0.75


def test_sum_of_text_is_refused():
    wb = workbook()
    with pytest.raises(PivotValidationError, match="holds text"):
        add(wb, values={"Product": "sum"})


def test_count_of_text_works():
    wb = workbook()
    add(wb, values={"Product": "count"})
    assert wb["Summary"]["B7"].value == 12


def test_value_caption_clash():
    wb = workbook(head=[*HEAD[:5], "Sum of Revenue"])
    with pytest.raises(PivotValidationError, match="already has a field"):
        add(wb, values={"Revenue": "sum"})


def test_base_data_is_not_modified():
    wb = workbook()
    add(wb)
    assert [list(r) for r in wb["Data"].iter_rows(min_row=2, values_only=True)] == BASE


def test_grand_total_flags_follow_excel_naming():
    import io
    import zipfile

    def xml(**kw):
        wb = workbook()
        add(wb, columns=["Quarter"], **kw)
        buf = io.BytesIO()
        wb.save(buf)
        return zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()

    bottom = xml(grand_total_row=False)
    assert 'rowGrandTotals="0"' in bottom and "colGrandTotals" not in bottom
    right = xml(grand_total_column=False)
    assert 'colGrandTotals="0"' in right and "rowGrandTotals" not in right
