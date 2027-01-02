"""The ranges of PivotInfo point at the right cells of the written sheet."""

import pathlib

import openpyxl
import pytest

import xlpivot

EXAMPLES = pathlib.Path(__file__).resolve().parent.parent / "examples" / "reports"


def data_sheet():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "D"
    ws.append(["Region", "Quarter", "Product", "Units", "Revenue"])
    n = 0
    for region in ("North", "South"):
        for quarter in ("Q1", "Q2"):
            for product in ("Widget", "Gadget"):
                n += 1
                ws.append([region, quarter, product, n, n * 100])
    return wb, ws


def cells(ws, ref):
    block = ws[ref]
    if not isinstance(block, tuple):
        return [block.value]
    return [c.value for row in (block if isinstance(block[0], tuple) else (block,)) for c in row]


def test_a_pivot_with_both_totals_and_two_values():
    wb, ws = data_sheet()
    out = wb.create_sheet("S")
    info = xlpivot.add(
        ws, target=out["A6"], name="P", rows=["Quarter", "Product"], columns=["Region"],
        values={"Units": "sum", "Revenue": "sum"},
    )  # fmt: skip
    s = wb["S"]
    assert info.filter_range is None
    assert cells(s, info.row_labels) == ["Q1", "Gadget", "Widget", "Q2", "Gadget", "Widget"]
    units = [v for ref in info.value_fields["Sum of Units"] for v in cells(s, ref)]
    revenue = [v for ref in info.value_fields["Sum of Revenue"] for v in cells(s, ref)]
    assert len(units) == len(revenue) == 12 and all(v is not None for v in units)
    assert [v * 100 for v in units] == revenue
    # compact layout: a quarter row holds the total of its products, so the grand total is
    # the sum of the two quarter rows of the same column
    first = cells(s, info.value_fields["Sum of Units"][0])  # Q1, Gadget, Widget, Q2, ...
    assert cells(s, info.grand_total_row)[0] == first[0] + first[3]
    assert cells(s, info.grand_total_column)[0] is not None
    assert cells(s, info.grand_total) == [36, 3600]


def test_filters_a_single_column_and_no_grand_column():
    wb, ws = data_sheet()
    out = wb.create_sheet("S")
    info = xlpivot.add(
        ws, target=out["B10"], name="P", rows=["Quarter"], filters=["Region", "Product"],
        values={"Units": "sum"},
    )  # fmt: skip
    s = wb["S"]
    assert info.location == "B10:C13"
    assert cells(s, info.filter_range) == ["Region", "(All)", "Product", "(All)"]
    assert info.row_labels == "B11:B12" and info.values == "C11:C12"
    assert info.grand_total_row == "C13" and info.grand_total_column is None
    assert info.grand_total is None
    assert info.value_fields == {"Sum of Units": ("C11:C12",)}
    assert cells(s, info.grand_total_row) == [36]


def test_values_on_rows_has_a_grand_total_row_for_each_value():
    wb, ws = data_sheet()
    out = wb.create_sheet("S")
    info = xlpivot.add(
        ws, target=out["A1"], name="P", rows=["Quarter"],
        values={"Units": "sum", "Revenue": "sum"}, values_on_rows=True,
    )  # fmt: skip
    s = wb["S"]
    assert cells(s, info.grand_total_row) == [36, 3600]
    assert [v for ref in info.value_fields["Sum of Units"] for v in cells(s, ref)] == [14, 22]
    assert [v for ref in info.value_fields["Sum of Revenue"] for v in cells(s, ref)] == [1400, 2200]


def test_no_grand_totals_means_no_grand_ranges():
    wb, ws = data_sheet()
    out = wb.create_sheet("S")
    info = xlpivot.add(
        ws, target=out["A1"], name="P", rows=["Quarter"], columns=["Region"],
        values={"Units": "sum"}, grand_total_row=False, grand_total_column=False,
    )  # fmt: skip
    assert info.grand_total_row is None and info.grand_total_column is None
    assert info.grand_total is None and info.values is not None


@pytest.mark.skipif(not EXAMPLES.exists(), reason="examples/ is not in the package")
@pytest.mark.parametrize("name", ["cost-report", "sales-report"])
def test_build_report_returns_the_ranges(tmp_path, name):
    import shutil

    work = tmp_path / "w"
    shutil.copytree(EXAMPLES, work)
    info = xlpivot.build_report(work / f"{name}.yml")
    wb = openpyxl.load_workbook(info.out)
    for p in info.pivots:
        assert p.values and p.row_labels and p.value_fields
        for refs in p.value_fields.values():
            assert all(isinstance(v, int | float) for r in refs for v in cells(wb[p.sheet], r))
