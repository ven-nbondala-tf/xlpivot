"""Pivot charts: what is written, and the errors for pivots a chart cannot be drawn from."""

import re
import zipfile

import pytest
from helpers import workbook

import xlpivot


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
    assert "<pivotSource><name>[c.xlsx]Summary!One</name>" in xml
    # the item rows only, without the grand total row, which no chart should draw
    assert "<f>Summary!$A$4:$A$6</f>" in xml and "<f>Summary!$B$4:$B$6</f>" in xml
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


def options_book(tmp_path, **kwargs):
    wb, ws, one, two, cols = built(tmp_path)
    source = {"two": two, "one": one, "cols": cols}[kwargs.pop("pivot", "two")]
    xlpivot.add_chart(ws, source, **kwargs)
    path = tmp_path / "o.xlsx"
    xlpivot.save(wb, path)
    return chart_xml(path), path


def test_titles_legend_position_labels_gridlines_and_axis_options(tmp_path):
    xml, path = options_book(
        tmp_path,
        kind="column",
        x_title="Region",
        y_title="Amount",
        legend="bottom",
        data_labels=True,
        label_format="#,##0",
        label_position="outside_end",
        y_min=0,
        y_max=1000,
        y_format="#,##0",
        gap_width=60,
        font_size=10,
        gridlines=False,
    )
    assert "<t>Region</t>" in xml.replace("a:t", "t") and "<t>Amount</t>" in xml.replace("a:t", "t")
    assert '<legendPos val="b"/>' in xml
    assert '<numFmt formatCode="#,##0"/>' in xml and '<dLblPos val="outEnd"/>' in xml
    assert '<showVal val="1"/>' in xml
    assert '<max val="1000"/>' in xml and '<min val="0"/>' in xml
    assert '<gapWidth val="60"/>' in xml and 'sz="1000"' in xml
    assert "<majorGridlines" not in xml
    assert "<a:r>" not in xml.split("<dLbls>")[1].split("</dLbls>")[0]
    assert xlpivot.check(path).ok


def test_stacked_and_percent_groupings_and_line_options(tmp_path):
    xml, _ = options_book(tmp_path, kind="bar", pivot="cols", grouping="stacked")
    assert '<grouping val="stacked"/>' in xml and '<overlap val="100"/>' in xml
    xml, _ = options_book(tmp_path, kind="column", pivot="cols", grouping="percent")
    assert '<grouping val="percentStacked"/>' in xml
    xml, _ = options_book(tmp_path, kind="line", markers=False, smooth=True, x_label_rotation=-45)
    assert '<symbol val="none"/>' in xml and '<smooth val="1"/>' in xml
    assert 'rot="-2700000"' in xml


def test_a_pie_chart_can_label_categories_and_percent(tmp_path):
    xml, _ = options_book(
        tmp_path,
        kind="pie",
        pivot="one",
        data_labels=True,
        label_content=("category", "percent"),
        label_position="best_fit",
        legend="left",
    )
    assert '<showCatName val="1"/>' in xml and '<showPercent val="1"/>' in xml
    assert '<dLblPos val="bestFit"/>' in xml and '<legendPos val="l"/>' in xml


@pytest.mark.parametrize(
    "kwargs, text",
    [
        ({"legend": "middle"}, "legend must be"),
        ({"grouping": "tall"}, "grouping must be"),
        ({"kind": "pie", "pivot": "one", "grouping": "stacked"}, "does not apply to a pie"),
        ({"label_content": ("size",)}, "label_content holds"),
        ({"label_content": ("percent",)}, "only for a pie"),
        ({"label_position": "above"}, "label_position for a column chart"),
        ({"y_min": 5, "y_max": 1}, "must be below"),
        ({"x_label_rotation": 120}, "-90 to 90"),
        ({"gap_width": 900}, "0 to 500"),
        ({"font_size": 2}, "4 to 72"),
        ({"kind": "pie", "pivot": "one", "x_title": "x"}, "do not apply to a pie"),
    ],
)
def test_bad_options_name_the_option(tmp_path, kwargs, text):
    with pytest.raises(xlpivot.PivotValidationError, match=text):
        options_book(tmp_path, **kwargs)


def test_the_chart_title_is_the_one_asked_for_not_the_series_name(tmp_path):
    xml, _ = options_book(tmp_path, kind="line", title="Revenue by region")
    assert "Revenue by region" in xml
    xml, _ = options_book(tmp_path, kind="column", pivot="one")
    assert "<title>" not in xml.split("<plotArea>")[0]


def test_bars_start_at_zero_unless_a_value_is_negative_or_the_caller_says_otherwise(tmp_path):
    xml, _ = options_book(tmp_path, kind="column", pivot="one")
    assert '<min val="0"/>' in xml
    xml, _ = options_book(tmp_path, kind="column", pivot="one", y_min=100)
    assert '<min val="100"/>' in xml
    xml, _ = options_book(tmp_path, kind="line", pivot="one")
    assert "<min " not in xml


def test_the_legend_never_overlays_the_plot(tmp_path):
    wb, ws, _, two, _ = built(tmp_path)
    xlpivot.add_chart(ws, two, kind="column", anchor="H3", legend="bottom", x_title="Region")
    path = tmp_path / "c.xlsx"
    xlpivot.save(wb, path)
    legend = re.search(r"<legend>.*?</legend>", chart_xml(path), re.DOTALL)
    assert legend and '<overlay val="0"/>' in legend.group(0)


def test_negative_bars_keep_their_fill_and_the_names_stay_at_the_edge(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    for row in range(2, 6):  # every other row a loss
        data.cell(row, 5).value = -abs(data.cell(row, 5).value or 10) if row % 2 else 50
    pivot = xlpivot.add(
        data, target=ws["A3"], name="Loss", rows=["Region"], values={"Revenue": "sum"}
    )
    xlpivot.add_chart(ws, pivot, kind="bar", anchor="H3")
    path = tmp_path / "c.xlsx"
    xlpivot.save(wb, path)
    xml = chart_xml(path)
    assert '<invertIfNegative val="0"/>' in xml
    assert '<tickLblPos val="low"/>' in xml


def test_the_axis_leaves_room_for_labels_past_the_longest_bars(tmp_path):
    from xlpivot.charts import _room_for_labels

    assert _room_for_labels([-646451.3, -290606.4, 333122.1], None) == (-1000000, 600000, 200000)
    assert _room_for_labels([10.0, 42.0], 0) == (0, 60, 20)
    assert _room_for_labels([], 0) == (0, None, None)
    assert _room_for_labels([0.0, 0.0], 0) == (0, None, None)

    wb, ws, one, _, _ = built(tmp_path)
    xlpivot.add_chart(ws, one, kind="column", anchor="H3", data_labels=True)
    path = tmp_path / "c.xlsx"
    xlpivot.save(wb, path)
    xml = chart_xml(path)
    assert "<max val=" in xml and "<majorUnit val=" in xml


def test_chart_errors_read_as_sentences(tmp_path):
    """No refusal may glue a whole sentence into 'xlpivot does not support ... yet.'"""
    wb, ws, one, two, cols = built(tmp_path)
    many = xlpivot.add(
        wb["Data"],
        target=ws["A40"],
        name="Many",
        rows=["Region", "Product"],
        values={"Revenue": "sum"},
    )
    values_on_rows = xlpivot.add(
        wb["Data"],
        target=ws["A55"],
        name="OnRows",
        rows=["Region"],
        values={"Revenue": "sum", "Units": "sum"},
        values_on_rows=True,
    )
    cases = [
        (many, "column", "exactly one row field"),
        (values_on_rows, "column", "values_on_rows"),
        (two, "pie", "one series"),
    ]
    for pivot, kind, words in cases:
        with pytest.raises(xlpivot.UnsupportedPivotFeature) as caught:
            xlpivot.add_chart(ws, pivot, kind=kind, anchor="H3")
        text = str(caught.value)
        assert words in text
        assert not re.search(r"does not support [A-Z]", text)
        assert not text.endswith(". yet.")


def test_no_refusal_passes_a_sentence_as_the_feature():
    import ast
    import pathlib

    root = pathlib.Path(xlpivot.__file__).parent
    for path in root.glob("*.py"):
        for node in ast.walk(ast.parse(path.read_text())):
            name = (
                getattr(node.func, "id", getattr(node.func, "attr", ""))
                if isinstance(node, ast.Call)
                else ""
            )
            if name != "UnsupportedPivotFeature" or not node.args:
                continue
            first = node.args[0]
            if isinstance(first, ast.JoinedStr) and first.values:
                first = first.values[0]
            text = (
                first.value
                if isinstance(first, ast.Constant) and isinstance(first.value, str)
                else ""
            )
            assert not text[:1].isupper(), (
                f"{path.name}:{node.lineno} passes a sentence as the feature"
            )
