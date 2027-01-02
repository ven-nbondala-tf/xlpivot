"""Column widths: the text Excel shows, and that every pivot cell fits its column."""

import datetime as dt
import decimal
import random
import zipfile

import openpyxl
import pytest

import xlpivot
from xlpivot import widths as fit
from xlpivot.cli import main


@pytest.mark.parametrize(
    ("value", "fmt", "shown"),
    [
        (1753038.71, '"$"#,##0.00', "$1,753,038.71"),
        (-1753038.71, '"$"#,##0.00', "-$1,753,038.71"),
        (-5.5, '"$"#,##0.00;("$"#,##0.00)', "($5.50)"),
        (1234.5, "#,##0", "1,235"),
        (0.1168, "0.00%", "11.68%"),
        (0.5, "0%", "50%"),
        (7, "General", "7"),
        (1.25, "General", "1.25"),
        (3, "0.000", "3.000"),
        (12345678, "#,##0,", "12,346"),
        (dt.datetime(2024, 3, 9), "yyyy-mm-dd", "2024-03-09"),
        (dt.datetime(2024, 3, 9), "d-mmm-yy", "9-Mar-24"),
        (dt.datetime(2024, 3, 9), "mmmm d, yyyy", "March 9, 2024"),
        (dt.datetime(2024, 3, 9, 14, 5), "h:mm AM/PM", "2:05 AM"),
        (True, "General", "TRUE"),
        ("text", "0.00", "text"),
        (None, "General", ""),
        (decimal.Decimal("2.50"), "0.0", "2.5"),
    ],
)
def test_display_text_follows_the_number_format(value, fmt, shown):
    assert fit.display_text(value, fmt) == shown


def test_display_text_keeps_a_number_with_a_date_format_general():
    assert fit.display_text(3.5, "yyyy-mm-dd") == "3.5"


def test_display_text_of_a_date_in_general_format():
    assert fit.display_text(dt.date(2024, 1, 2), "General") == "2024-01-02"
    assert fit.display_text(dt.datetime(2024, 1, 2, 3, 4, 5), "General") == "2024-01-02 03:04:05"


def test_a_huge_number_in_general_format_is_shown_short():
    assert len(fit.display_text(1e15 + 0.5, "General")) <= 12


def test_non_finite_numbers_show_as_errors():
    assert fit.display_text(float("nan"), "General") == "#NUM!"


def test_text_width_counts_wide_and_bold_text():
    assert fit.text_width("日本") == 4.0
    assert fit.text_width("Total", bold=True) > fit.text_width("Total")
    assert fit.text_width("iii") < fit.text_width("000")


def book(rows=60, seed=1):
    rnd = random.Random(seed)
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Department", "Account", "Month", "Entity", "Amount", "Units"])
    for dep in ("Facilities", "Marketing", "Research and Development"):
        for acc in ("Rent", "Advertising spend", "Salaries"):
            for m in range(1, 13):
                data.append(
                    [dep, acc, dt.datetime(2024, m, 1), rnd.choice(["US", "UK"]),
                     round(rnd.uniform(-5e5, 3e6), 2), rnd.randint(1, 99999)]
                )  # fmt: skip
    return wb, data


CASES = [
    {"rows": ["Department", "Account"], "values": {"Amount": ("sum", "currency")}},
    {"rows": ["Department"], "columns": ["Entity"], "values": {"Amount": ("sum", "currency")}},
    {"rows": ["Department"], "values": {"Amount": "sum", "Units": "sum"}, "layout": "outline"},
    {"rows": ["Department", "Account"], "values": {"Amount": "sum"}, "layout": "tabular"},
    {
        "rows": ["Month"],
        "values": {"Amount": ("sum", "currency")},
        "group_dates": {"Month": ["years", "months"]},
    },
    {
        "rows": ["Department"],
        "columns": ["Entity"],
        "values": {"Amount": "sum"},
        "show_values_as": {"Amount": "percent_of_total"},
    },
    {"rows": ["Account"], "values": {"Amount": ("sum", "number2")}, "filters": ["Department"]},
]


def width_of(ws, column):
    return fit.current_width(ws, column)


@pytest.mark.parametrize("kw", CASES)
def test_every_pivot_cell_fits_its_column(kw):
    wb, data = book()
    summary = wb.create_sheet("Summary")
    info = xlpivot.add(data, target=summary["A5"], name="P", **kw)
    ws = wb["Summary"]
    from openpyxl.utils import range_boundaries

    c0, r0, c1, r1 = range_boundaries(info.location)
    for row in range(r0, r1 + 1):
        for col in range(c0, c1 + 1):
            cell = ws.cell(row, col)
            if cell.value is None:
                continue
            need = fit.text_width(fit.display_text(cell.value, cell.number_format))
            assert need <= width_of(ws, col) + 1e-9, (cell.coordinate, cell.value)
    for row in range(1, r0):  # the filter cells
        for col in range(c0, c1 + 1):
            cell = ws.cell(row, col)
            if cell.value is not None:
                assert fit.text_width(str(cell.value)) <= width_of(ws, col) + 1e-9


def test_the_pl_shape_no_longer_shows_hashes():
    wb, data = book()
    for r in data.iter_rows(min_row=2):
        r[4].value = 1753038.71
    xlpivot.add(
        data,
        target=wb.create_sheet("Summary")["A5"],
        name="PL",
        rows=["Department", "Account"],
        columns=["Entity"],
        values={"Amount": ("sum", "currency")},
        filters=["Month"],
    )
    ws = wb["Summary"]
    biggest = max(
        (c for row in ws.iter_rows() for c in row if isinstance(c.value, int | float)),
        key=lambda c: c.value,
    )
    shown = fit.display_text(biggest.value, biggest.number_format)
    assert shown.startswith("$") and "," in shown
    assert width_of(ws, biggest.column) > len(shown)
    assert width_of(ws, 1) > len("Research and Development")


def test_autofit_only_widens():
    wb, data = book()
    summary = wb.create_sheet("Summary")
    summary.column_dimensions["A"].width = 70
    summary.column_dimensions["B"].width = 5
    xlpivot.add(
        data,
        target=summary["A3"],
        name="P",
        rows=["Department"],
        values={"Amount": ("sum", "currency")},
    )
    assert width_of(summary, 1) == 70
    assert width_of(summary, 2) > 5


def test_a_column_spanning_several_columns_is_split_when_one_needs_more():
    wb, data = book()
    summary = wb.create_sheet("Summary")
    summary.column_dimensions.group("A", "C", hidden=False)
    summary.column_dimensions["A"].width = 6
    xlpivot.add(
        data,
        target=summary["A3"],
        name="P",
        rows=["Department"],
        values={"Amount": ("sum", "currency")},
    )
    assert width_of(summary, 1) > 6


def test_autofit_false_leaves_the_widths_and_turns_excels_flag_off(tmp_path):
    wb, data = book()
    summary = wb.create_sheet("Summary")
    xlpivot.add(data, target=summary["A3"], name="P", rows=["Department"], values={"Amount": "sum"},
                autofit=False)  # fmt: skip
    path = tmp_path / "off.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        pivot = z.read("xl/pivotTables/pivotTable1.xml").decode()
        sheet = z.read("xl/worksheets/sheet2.xml").decode()
    assert "useAutoFormatting" not in pivot
    assert "<cols>" not in sheet


def test_autofit_true_keeps_excels_flag_on(tmp_path):
    wb, data = book()
    xlpivot.add(data, target=wb.create_sheet("Summary")["A3"], name="P", rows=["Department"],
                values={"Amount": "sum"})  # fmt: skip
    path = tmp_path / "on.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        assert 'useAutoFormatting="1"' in z.read("xl/pivotTables/pivotTable1.xml").decode()


def test_autofit_must_be_true_or_false():
    wb, data = book()
    with pytest.raises(xlpivot.PivotValidationError):
        xlpivot.add(data, target=wb.create_sheet("S")["A3"], name="P", rows=["Department"],
                    values={"Amount": "sum"}, autofit="yes")  # fmt: skip


def test_refresh_leaves_column_widths_as_they_are(tmp_path):
    wb, data = book()
    xlpivot.add(data, target=wb.create_sheet("Summary")["A3"], name="P", rows=["Department"],
                values={"Amount": ("sum", "currency")}, autofit=False)  # fmt: skip
    path = tmp_path / "raw.xlsx"
    wb.save(path)
    xlpivot.refresh(path, tmp_path / "again.xlsx")
    again = openpyxl.load_workbook(tmp_path / "again.xlsx")["Summary"]
    assert not again.column_dimensions  # a pivot written without autofit stays that way

    wb2, data2 = book()
    xlpivot.add(data2, target=wb2.create_sheet("Summary")["A3"], name="P", rows=["Department"],
                values={"Amount": ("sum", "currency")})  # fmt: skip
    wb2["Data"]["A2"].value = "A department with a much longer name than any other one"
    path2 = tmp_path / "grown.xlsx"
    wb2.save(path2)
    before = fit.current_width(openpyxl.load_workbook(path2)["Summary"], 1)
    xlpivot.refresh(path2, tmp_path / "grown2.xlsx")
    after = fit.current_width(openpyxl.load_workbook(tmp_path / "grown2.xlsx")["Summary"], 1)
    assert after == before  # refresh changes the pivot parts only; Excel refits on its refresh


def test_the_data_sheet_has_widths_and_a_frozen_header(tmp_path):
    import pandas as pd

    frame = pd.DataFrame(
        {
            "Department": ["Research and Development", "IT"],
            "Month": [dt.datetime(2024, 1, 1), dt.datetime(2024, 2, 1)],
            "Amount": [1753038.71, 2.5],
        }
    )
    out = tmp_path / "d.xlsx"
    xlpivot.from_dataframe(frame, out, rows=["Department"], values={"Amount": "sum"})
    data = openpyxl.load_workbook(out)["Data"]
    assert data.freeze_panes == "A2"
    assert fit.current_width(data, 1) >= fit.text_width("Research and Development")
    assert fit.current_width(data, 2) >= fit.text_width("2024-01-01")
    assert fit.current_width(data, 3) >= fit.text_width("1753038.71")
    off = tmp_path / "off.xlsx"
    xlpivot.from_dataframe(frame, off, rows=["Department"], values={"Amount": "sum"}, autofit=False)
    data = openpyxl.load_workbook(off)["Data"]
    assert data.freeze_panes is None
    assert not data.column_dimensions


def test_data_widths_are_capped_and_a_long_column_is_sampled():
    wide = ["x" * 200] * 3000 + ["short"]
    widths = fit.fit_data_columns(["Text", "Num", "Mixed"], [
        [v, i * 1.5, None if i % 2 else dt.datetime(2024, 1, 1)] for i, v in enumerate(wide)
    ])  # fmt: skip
    assert widths[0] == fit.MAX_WIDTH
    assert widths[1] >= len("4,498.5")
    assert fit.MIN_WIDTH <= widths[2] <= fit.MAX_WIDTH


def test_cli_no_autofit(tmp_path):
    csv = tmp_path / "s.csv"
    csv.write_text("Region,Revenue\nA long region name here,1753038.71\nB,2\n")
    on, off = tmp_path / "on.xlsx", tmp_path / "off.xlsx"
    assert main(["build", str(csv), "--rows", "Region", "--values", "Revenue:sum:currency",
                 "-o", str(on)]) == 0  # fmt: skip
    assert main(["build", str(csv), "--rows", "Region", "--values", "Revenue:sum:currency",
                 "--no-autofit", "-o", str(off)]) == 0  # fmt: skip
    assert fit.current_width(openpyxl.load_workbook(on)["Summary"], 1) > 20
    assert not openpyxl.load_workbook(off)["Summary"].column_dimensions
    assert not openpyxl.load_workbook(off)["Data"].column_dimensions


def test_a_spec_can_turn_autofit_off(tmp_path):
    (tmp_path / "s.csv").write_text("Region,Revenue\nA long region name here,1753038.71\nB,2\n")
    spec = tmp_path / "r.yml"
    spec.write_text(
        "output: o.xlsx\nsources:\n  s: {path: s.csv}\nsheets:\n  - name: Summary\n"
        "    pivots:\n      - source: s\n        rows: [Region]\n        values: [[Revenue, sum]]\n"
        "        autofit: false\n"
    )
    xlpivot.build_report(spec)
    assert not openpyxl.load_workbook(tmp_path / "o.xlsx")["Summary"].column_dimensions


# ---- the public xlpivot.autofit(ws, cells)


def _table_sheet():
    import openpyxl
    from openpyxl.styles import Alignment, Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "A long report title in a large bold font"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "Total"
    ws["B2"] = 2410413.69
    ws["B2"].number_format = '"$"#,##0.00'
    ws["C2"] = "=SUM(B2:B3)"
    ws["D2"] = "x" * 100
    ws["A5"] = "text that wraps in its cell and so does not set the width"
    ws["A5"].alignment = Alignment(wrap_text=True)
    ws.merge_cells("F1:H1")
    ws["F1"] = "a merged heading that is wider than its three columns together"
    return ws


def test_autofit_widens_to_the_shown_text_and_returns_what_it_set():
    import xlpivot

    ws = _table_sheet()
    done = xlpivot.autofit(ws)
    assert set(done) == {"B", "D"}
    assert 11 <= done["B"] <= 14  # "$2,410,413.69" in a currency format
    assert done["D"] == 60.0  # bounded
    assert ws.column_dimensions["B"].width == done["B"]
    for letter in "ACFGH":  # a title, a formula, a merged heading, wrapped text
        assert letter not in done


def test_autofit_only_widens_and_a_second_call_changes_nothing():
    import xlpivot

    ws = _table_sheet()
    ws.column_dimensions["B"].width = 40
    assert "B" not in xlpivot.autofit(ws)
    assert ws.column_dimensions["B"].width == 40
    xlpivot.autofit(ws)
    assert xlpivot.autofit(ws) == {}


def test_autofit_takes_a_range_and_refuses_a_bad_one():
    import pytest

    import xlpivot
    from xlpivot.errors import PivotValidationError

    ws = _table_sheet()
    assert set(xlpivot.autofit(ws, "B2:B2")) == {"B"}
    with pytest.raises(PivotValidationError, match="cells must be a range"):
        xlpivot.autofit(_table_sheet(), "not a range")


def test_autofit_leaves_hidden_columns_and_uses_bold_and_indent():
    import openpyxl
    from openpyxl.styles import Alignment, Font

    import xlpivot

    ws = openpyxl.Workbook().active
    ws["A1"] = "Region name here"
    ws["B1"] = "Region name here"
    ws["B1"].font = Font(bold=True)
    ws["C1"] = "Region name here"
    ws["C1"].alignment = Alignment(indent=3)
    ws["D1"] = "a hidden column with long text in it"
    ws.column_dimensions["D"].hidden = True
    done = xlpivot.autofit(ws)
    assert "D" not in done
    assert done["A"] < done["B"] < done["C"]
