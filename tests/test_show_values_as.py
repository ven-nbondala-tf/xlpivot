"""Show values as (percent of total, column, row), compared with pivots Excel for Mac built.

Excel divides the aggregate of a cell by the aggregate of the grand total, the column or the row
in the same way (sum by sum, average by average). A group with no numbers shows 0. A total of zero
or an empty total shows #DIV/0!, written as an error value.
"""

import io
import json
import pathlib
import re
import zipfile

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot import UnsupportedPivotFeature

REF = json.loads((pathlib.Path(__file__).parent / "golden/show_values_as.json").read_text())
KIND = {"tot": "percent_of_total", "col": "percent_of_column", "row": "percent_of_row"}
CASES: dict[str, tuple[list[tuple[int, int, object]], dict]] = {}


def case(name, edits=(), **options):
    CASES[name] = (list(edits), options)


for tag, kind in KIND.items():
    show = {"Revenue": kind}
    case(f"s_{tag}_cross", rows=["Region"], columns=["Quarter"], show_values_as=show)
    case(f"s_{tag}_rows", rows=["Region", "Product"], show_values_as=show)
    case(
        f"s_{tag}_two_rows_col",
        rows=["Region", "Product"],
        columns=["Quarter"],
        show_values_as=show,
    )
    case(
        f"s_{tag}_nogrand", rows=["Region"], columns=["Quarter"], show_values_as=show,
        grand_total_row=False, grand_total_column=False,
    )  # fmt: skip
    case(f"t_two_col_{tag}", rows=["Region"], columns=["Quarter", "Channel"], show_values_as=show)
    for how in ("average", "count", "max", "min"):
        case(
            f"t_{how}_{tag}", rows=["Region"], columns=["Quarter"], values={"Revenue": how},
            show_values_as=show,
        )  # fmt: skip
    case(
        f"t_missing_{tag}", edits=[(6, 2, "Q2"), (7, 2, "Q2")], rows=["Region"],
        columns=["Quarter"], show_values_as=show,
    )  # fmt: skip
case(
    "s_tot_two_values", rows=["Region"], columns=["Quarter"],
    values={"Revenue": "sum", "Units": "sum"}, show_values_as={"Revenue": "percent_of_total"},
)  # fmt: skip
BLANK = [(6, 5, None), (7, 5, None)]
for name, how, tag in (
    ("t_blank_col", "sum", "col"),
    ("t_blank_row", "sum", "row"),
    ("t_blank_average_col", "average", "col"),
    ("t_blank_max_row", "max", "row"),
    ("t_blank_min_tot", "min", "tot"),
):
    case(
        name, edits=BLANK, rows=["Region"], columns=["Quarter"], values={"Revenue": how},
        show_values_as={"Revenue": KIND[tag]},
    )  # fmt: skip
case(
    "t_neg", edits=[(2, 5, -150)], rows=["Region"], columns=["Quarter"],
    show_values_as={"Revenue": "percent_of_total"},
)  # fmt: skip
case(
    "t_filter_tot", rows=["Region"], filters=["Channel"],
    show_values_as={"Revenue": "percent_of_total"},
)  # fmt: skip
case(
    "t_two_calc", rows=["Region"], columns=["Quarter"],
    values={"Revenue": "sum", "Units": "sum"},
    show_values_as={"Revenue": "percent_of_row", "Units": "percent_of_column"},
)  # fmt: skip
case(
    "t_vor_col", rows=["Region", "Product"], values={"Revenue": "sum", "Units": "sum"},
    values_on_rows=True, show_values_as={"Revenue": "percent_of_column"},
)  # fmt: skip
case(
    "t_vor_row_cross", rows=["Region"], columns=["Quarter"],
    values={"Revenue": "sum", "Units": "sum"}, values_on_rows=True,
    show_values_as={"Revenue": "percent_of_row"},
)  # fmt: skip
ZERO = [(r, 5, 0) for r in range(2, 14)]
Q1 = [(r, 5, None) for r in (2, 3, 6, 7, 10, 11)]
EAST = [(r, 5, None) for r in (2, 3, 4, 5)]
KINDS = {"tot": "percent_of_total", "col": "percent_of_column", "row": "percent_of_row"}
case(
    "t_zero_row",
    edits=[(r, 5, 0) for r in range(6, 10)],
    rows=["Region"],
    columns=["Quarter"],
    show_values_as={"Revenue": "percent_of_row"},
)
case(
    "t_zero_tot",
    edits=ZERO,
    rows=["Region"],
    columns=["Quarter"],
    show_values_as={"Revenue": "percent_of_total"},
)
for tag, kind in KINDS.items():
    show = {"Revenue": kind}
    case(f"u_emptycol_{tag}", edits=Q1, rows=["Region"], columns=["Quarter"], show_values_as=show)
    case(
        f"u_zerocol_{tag}",
        edits=[(r, 5, 0) for r, _, _ in Q1],
        rows=["Region"],
        columns=["Quarter"],
        show_values_as=show,
    )
    case(f"u_emptyrow_{tag}", edits=EAST, rows=["Region"], columns=["Quarter"], show_values_as=show)
    case(
        f"u_emptycol_avg_{tag}",
        edits=Q1,
        rows=["Region"],
        columns=["Quarter"],
        values={"Revenue": "average"},
        show_values_as=show,
    )
    case(
        f"u_emptycol_rows_{tag}",
        edits=Q1,
        rows=["Region", "Product"],
        columns=["Quarter"],
        show_values_as=show,
    )
assert set(CASES) == set(REF), set(CASES) ^ set(REF)


def build(name):
    edits, options = CASES[name]
    wb = workbook()
    for row, col, value in edits:
        wb["Data"].cell(row, col).value = value
    options = {"values": {"Revenue": "sum"}, **options}
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1", **options)
    return wb


@pytest.mark.parametrize("name", sorted(CASES))
def test_matches_excel(name):
    wb = build(name)
    got = {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }
    want = {k: v[0] for k, v in REF[name]["cells"].items()}
    assert got.keys() == want.keys()
    for key, value in want.items():
        if isinstance(value, float):
            assert got[key] == pytest.approx(value, rel=1e-9, abs=1e-12), key
        else:
            assert got[key] == value, key
    buf = io.BytesIO()
    wb.save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    for tag, expected in REF[name]["xml"].items():
        pattern = rf"<{tag}[ >].*?</{tag}>|<{tag}[^>]*/>"
        found = re.search(pattern, xml, re.S)
        if tag == "dataFields" and expected:
            expected = re.sub(r' numFmtId="(?!10")\d+"', "", expected)
            found_text = re.sub(r' numFmtId="(?!10")\d+"', "", found[0])
            assert found_text == expected, tag
        elif tag != "location":
            assert (found[0] if found else None) == expected, tag


@pytest.mark.parametrize("name", sorted(CASES))
def test_percent_cells_use_the_percent_format(name):
    wb = build(name)
    formats = {
        c.number_format
        for r in wb["Summary"].iter_rows()
        for c in r
        if isinstance(c.value, float) and c.number_format != "General"
    }
    assert formats <= {"0.00%"}


@pytest.mark.parametrize("name", sorted(CASES))
def test_current_and_survives_refresh_and_resave(name, tmp_path):
    path = tmp_path / "p.xlsx"
    build(name).save(path)
    assert xlpivot.check(path).ok, str(xlpivot.check(path))
    before = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert xlpivot.refresh(path).ok
    after = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert before == after
    again = openpyxl.load_workbook(path)
    resaved = tmp_path / "o.xlsx"
    again.save(resaved)
    assert xlpivot.check(resaved).ok


def test_a_total_of_zero_shows_an_error_value_like_excel():
    wb = build("u_emptycol_col")
    cell = wb["Summary"]["B5"]
    assert cell.value == "#DIV/0!"
    assert cell.data_type == "e"
    assert wb["Summary"]["C5"].data_type == "n"


def test_bad_requests():
    wb = workbook()

    def go(**kw):
        return xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"],
            values={"Revenue": "sum", "Units": "sum"}, **kw,
        )  # fmt: skip

    with pytest.raises(xlpivot.PivotValidationError, match="not a value field"):
        go(show_values_as={"Nope": "percent_of_total"})
    with pytest.raises(xlpivot.PivotValidationError, match="percent_of_total"):
        go(show_values_as={"Revenue": "percent"})
    with pytest.raises(xlpivot.PivotValidationError, match="dict"):
        go(show_values_as=["Revenue"])
    with pytest.raises(UnsupportedPivotFeature, match="sorting by value"):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"],
            values={"Revenue": "sum"}, show_values_as={"Revenue": "percent_of_total"},
            sort_by_value={"Region": "desc"},
        )  # fmt: skip
    with pytest.raises(xlpivot.PivotValidationError, match="more than once"):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"],
            values=[("Revenue", "sum"), ("Revenue", "count")],
            show_values_as={"Revenue": "percent_of_total"},
        )  # fmt: skip


def test_a_value_can_be_named_as_a_pair_and_keep_its_own_format():
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"],
        values=[("Revenue", "sum", "0.0%"), ("Revenue", "count")],
        show_values_as={("Revenue", "SUM"): "Percent_Of_Total"},
    )  # fmt: skip
    assert wb["Summary"]["B4"].number_format == "0.0%"
    assert wb["Summary"]["B4"].value == pytest.approx(0.322033898)
    assert wb["Summary"]["C4"].value == 4
