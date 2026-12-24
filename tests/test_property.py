"""Random small sources and random valid option combinations.

For every combination xlpivot accepts, the numbers in the pivot equal a pandas groupby,
check() says the file is current, and openpyxl can open the file again.
"""

import io

import openpyxl
import pytest
from hypothesis import HealthCheck, assume, given, settings
from hypothesis import strategies as st
from helpers import pivot_numbers

import xlpivot
from xlpivot.errors import UnsupportedPivotFeature

pytest.importorskip("pandas")

AXIS = ["A", "B", "C", "D"]
NUMS = ["E", "F"]
HEAD = [*AXIS, *NUMS]
CATS = {f: [f"{f}{i}" for i in range(3)] for f in AXIS}


@st.composite
def sources(draw):
    n = draw(st.integers(min_value=2, max_value=14))
    rows = []
    for _ in range(n):
        row = [draw(st.sampled_from(CATS[f])) for f in AXIS]
        row += [draw(st.integers(min_value=-50, max_value=500)) for _ in NUMS]
        rows.append(row)
    return rows


@st.composite
def requests(draw):
    fields = draw(st.permutations(AXIS))
    n_rows = draw(st.integers(min_value=0, max_value=3))
    n_cols = draw(st.integers(min_value=0, max_value=min(2, 4 - n_rows)))
    rows, cols = list(fields[:n_rows]), list(fields[n_rows : n_rows + n_cols])
    n_vals = draw(st.integers(min_value=1, max_value=4))
    pairs = draw(
        st.lists(
            st.tuples(st.sampled_from(NUMS), st.sampled_from(["sum", "count", "min", "max"])),
            min_size=n_vals,
            max_size=n_vals,
            unique=True,
        )
    )
    layout = draw(st.sampled_from(["compact", "outline", "tabular"]))
    opts = {
        "layout": layout,
        "grand_total_row": draw(st.booleans()),
        "grand_total_column": draw(st.booleans()),
        "subtotals": draw(
            st.one_of(
                st.booleans(),
                st.fixed_dictionaries({}, optional={f: st.booleans() for f in [*rows, *cols]}),
            )
        ),
        "classic": draw(st.booleans()) if layout == "tabular" else False,
        "values_on_rows": draw(st.booleans()) if layout == "compact" else False,
    }
    if layout != "tabular":
        opts["subtotal_position"] = draw(st.sampled_from(["top", "bottom"]))
    if layout != "compact":
        opts["repeat_item_labels"] = draw(st.booleans())
    return rows, cols, pairs, opts


@settings(
    max_examples=120,
    deadline=None,
    suppress_health_check=[HealthCheck.too_slow, HealthCheck.filter_too_much],
)
@given(data=sources(), request=requests())
def test_random_pivots_match_pandas(tmp_path_factory, data, request):
    rows, cols, pairs, opts = request
    assume(rows or cols)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(HEAD)
    for r in data:
        ws.append(r)
    wb.create_sheet("Summary")
    try:
        xlpivot.add(
            ws, target=wb["Summary"]["A3"], name="P", rows=rows, columns=cols, values=pairs, **opts
        )
    except UnsupportedPivotFeature:
        assume(False)
    buf = io.BytesIO()
    wb.save(buf)
    back = openpyxl.load_workbook(io.BytesIO(buf.getvalue()))
    shown = sorted(
        float(c.value)
        for line in back["Summary"].iter_rows()
        for c in line
        if isinstance(c.value, (int, float))
    )
    want = pivot_numbers(
        data,
        rows,
        cols,
        pairs,
        subtotals=opts["subtotals"],
        grand_total_row=opts["grand_total_row"],
        grand_total_column=opts["grand_total_column"],
        head=HEAD,
    )
    assert shown == pytest.approx(want)
    path = tmp_path_factory.mktemp("p") / "p.xlsx"
    path.write_bytes(buf.getvalue())
    report = xlpivot.check(path)
    assert report.ok, str(report)
