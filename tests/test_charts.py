"""Pivot charts: what is written, and the errors for pivots a chart cannot be drawn from."""

import re
import zipfile

import pytest

import xlpivot
from tests.helpers import workbook


def built(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    one = xlpivot.add(data, target=ws["A3"], name="One", rows=["Region"], values={"Revenue": "sum"})
    two = xlpivot.add(
        data,
        target=ws["A14"],
        name="Two",
        rows=["Region"],
        values={"Revenue": "sum", "Units": "sum"},
    )
    cols = xlpivot.add(
        data,
        target=ws["A25"],
        name="Cols",
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": "sum"},
    )
    return wb, ws, one, two, cols


def chart_xml(path, n=1):
    with zipfile.ZipFile(path) as z:
        return z.read(f"xl/charts/chart{n}.xml").decode()


def test_a_chart_is_tied_to_its_pivot_and_carries_the_values_of_the_cells(tmp_path):
    wb, ws, one, _, _ = built(tmp_path)
    xlpivot.add_chart(ws, one, kind="column", anchor="H3", title="Revenue")
    path = tmp_path / "c.xlsx"
    xlpivot.save(wb, path)
    xml = chart_xml(path)
    assert "<pivotSource><name>[Book1.xlsx]Summary!One</name>" in xml
    # to the last row of the pivot, grand total included, as Excel writes it; points for items
    assert "<f>Summary!$A$4:$A$7</f>" in xml and "<f>Summary!$B$4:$B$7</f>" in xml
    assert re.search(r"<cat><strRef>.*<strCache><ptCount val=\"3\"/>", xml)
    assert '<numCache><formatCode>General</formatCode><ptCount val="3"/>' in xml
    assert xlpivot.check(path).ok


def test_one_series_for_each_value_field_and_each_column_item(tmp_path):
    wb, ws, _, two, cols = built(tmp_path)
    xlpivot.add_chart(ws, two, kind="line", anchor="H3")
    xlpivot.add_chart(ws, cols, kind="bar", anchor="H20")
    path = tmp_path / "c.xlsx"
    xlpivot.save(wb, path)
    assert chart_xml(path, 1).count("<ser>") == 2
    assert chart_xml(path, 2).count("<ser>") == 2
    assert '<barDir val="bar"/>' in chart_xml(path, 2)


def test_colors_and_legend(tmp_path):
    wb, ws, one, two, _ = built(tmp_path)
    xlpivot.add_chart(ws, one, kind="pie", anchor="H3", colors=["#1F4E79", "4BA3E3"])
    xlpivot.add_chart(ws, two, kind="column", anchor="H20", colors=["1F4E79"], legend=False)
    path = tmp_path / "c.xlsx"
    xlpivot.save(wb, path)
    pie, column = chart_xml(path, 1), chart_xml(path, 2)
    assert "1F4E79" in pie and "<legend>" in pie
    assert "<legend>" not in column and "1F4E79" in column


@pytest.mark.parametrize(
    "call, text",
    [
        (lambda ws, i: xlpivot.add_chart(ws, i[0], kind="area"), "kind must be one of"),
        (lambda ws, i: xlpivot.add_chart(ws, i[0], colors=["red"]), "six hex digits"),
        (lambda ws, i: xlpivot.add_chart(ws, i[1], kind="pie"), "pie chart draws one series"),
        (lambda ws, i: xlpivot.add_chart(ws, i[2], kind="pie"), "pie chart draws one series"),
    ],
)
def test_bad_requests_name_the_problem(tmp_path, call, text):
    wb, ws, one, two, cols = built(tmp_path)
    with pytest.raises(
        xlpivot.PivotValidationError
        if "kind" in text or "hex" in text
        else xlpivot.UnsupportedPivotFeature,
        match=text,
    ):
        call(ws, (one, two, cols))


def test_pivots_a_chart_cannot_be_drawn_from(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    two_rows = xlpivot.add(
        data, target=ws["A3"], name="Deep", rows=["Region", "Quarter"], values={"Revenue": "sum"}
    )
    on_rows = xlpivot.add(
        data,
        target=ws["A20"],
        name="OnRows",
        rows=["Region"],
        values={"Revenue": "sum", "Units": "sum"},
        values_on_rows=True,
    )
    with pytest.raises(xlpivot.UnsupportedPivotFeature, match="exactly one row field"):
        xlpivot.add_chart(ws, two_rows)
    with pytest.raises(xlpivot.UnsupportedPivotFeature, match="values_on_rows"):
        xlpivot.add_chart(ws, on_rows)
