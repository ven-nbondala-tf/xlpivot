"""xlpivot.from_dataframe: a DataFrame to a workbook with one pivot."""

import datetime as dt
import decimal

import openpyxl
import pandas as pd
import pytest

import xlpivot
from xlpivot.errors import PivotValidationError


def frame():
    return pd.DataFrame(
        {
            "Region": ["East", "West", "East", "West", None],
            "Day": pd.to_datetime(
                ["2026-01-05", "2026-01-05", "2026-01-06", "2026-01-06", "2026-01-06"]
            ),
            "Revenue": [
                decimal.Decimal("10.50"),
                decimal.Decimal("20.25"),
                decimal.Decimal("5"),
                None,
                1,
            ],
            "Units": [1, 2, 3, 4, 5],
            "Paid": [True, False, True, True, False],
        }
    )


def test_one_call_writes_data_and_a_pivot_that_check_accepts(tmp_path):
    path = tmp_path / "r.xlsx"
    info = xlpivot.from_dataframe(
        frame(), path, rows=["Region"], values={"Revenue": ("sum", "currency")}
    )
    assert (info.sheet, info.name) == ("Summary", "Pivot")
    report = xlpivot.check(path)
    assert report.ok and report.pivots[0].status == "current"
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames == ["Data", "Summary"]
    assert [c.value for c in wb["Data"][1]] == ["Region", "Day", "Revenue", "Units", "Paid"]


def test_cells_decimal_missing_booleans_and_dates(tmp_path):
    path = tmp_path / "r.xlsx"
    xlpivot.from_dataframe(frame(), path, rows=["Region"], values={"Units": "sum"})
    data = openpyxl.load_workbook(path)["Data"]
    assert data["C2"].value == 10.5 and data["C5"].value is None
    assert data["A6"].value is None
    assert data["E2"].value is True and data["E3"].value is False
    assert data["B2"].value == dt.datetime(2026, 1, 5)
    assert data["B2"].number_format == "yyyy-mm-dd"


def test_a_date_with_a_time_keeps_the_default_format(tmp_path):
    f = frame()
    f.loc[0, "Day"] = pd.Timestamp("2026-01-05 13:30")
    path = tmp_path / "r.xlsx"
    xlpivot.from_dataframe(f, path, rows=["Region"], values={"Units": "sum"})
    assert openpyxl.load_workbook(path)["Data"]["B2"].number_format != "yyyy-mm-dd"


def test_a_date_column_can_be_the_row_field(tmp_path):
    path = tmp_path / "r.xlsx"
    xlpivot.from_dataframe(frame(), path, rows=["Day"], values={"Units": "sum"})
    assert xlpivot.check(path).ok


def test_time_zones_are_dropped_not_converted(tmp_path):
    f = pd.DataFrame(
        {
            "R": ["a", "b"],
            "T": pd.to_datetime(["2026-01-05 10:00", "2026-01-06 11:00"]).tz_localize("UTC"),
            "V": [1, 2],
        }
    )
    path = tmp_path / "r.xlsx"
    xlpivot.from_dataframe(f, path, rows=["R"], values={"V": "sum"})
    assert openpyxl.load_workbook(path)["Data"]["B2"].value == dt.datetime(2026, 1, 5, 10, 0)


def test_options_pass_through_to_add(tmp_path):
    path = tmp_path / "r.xlsx"
    info = xlpivot.from_dataframe(
        frame(),
        path,
        rows=["Region"],
        columns=["Paid"],
        values=[("Units", "sum"), ("Units", "count")],
        layout="tabular",
        name="ByRegion",
        pivot_sheet="Report",
        target="B2",
    )
    assert (info.name, info.sheet) == ("ByRegion", "Report")
    assert xlpivot.check(path).ok


def test_a_spark_style_object_is_collected_with_topandas(tmp_path):
    class Spark:
        def toPandas(self):  # noqa: N802
            return frame()

    path = tmp_path / "r.xlsx"
    xlpivot.from_dataframe(Spark(), path, rows=["Region"], values={"Units": "sum"})
    assert xlpivot.check(path).ok


def test_more_rows_than_excel_allows_is_refused_before_writing(tmp_path):
    big = pd.DataFrame({"R": ["a"] * 1_048_576, "V": 1})
    path = tmp_path / "r.xlsx"
    with pytest.raises(PivotValidationError, match="1,048,575"):
        xlpivot.from_dataframe(big, path, rows=["R"], values={"V": "sum"})
    assert not path.exists()


@pytest.mark.parametrize(
    ("make", "match"),
    [
        (lambda: pd.DataFrame({0: [1]}), "non-empty text"),
        (lambda: pd.DataFrame([[1, 2]], columns=["a", "a"]), "duplicate"),
        (
            lambda: pd.DataFrame([[1]], columns=pd.MultiIndex.from_tuples([("a", "b")])),
            "multi-level",
        ),
        (lambda: pd.DataFrame({"R": ["a"], "V": [dt.timedelta(1)]}), "(?i)timedelta"),
        (lambda: [1, 2], "pandas, Polars or Spark"),
    ],
)
def test_bad_frames_get_clear_errors(tmp_path, make, match):
    with pytest.raises(PivotValidationError, match=match):
        xlpivot.from_dataframe(make(), tmp_path / "r.xlsx", rows=["R"], values={"V": "sum"})


def test_same_sheet_names_are_refused(tmp_path):
    with pytest.raises(PivotValidationError, match="different sheets"):
        xlpivot.from_dataframe(
            frame(),
            tmp_path / "r.xlsx",
            rows=["Region"],
            values={"Units": "sum"},
            data_sheet="X",
            pivot_sheet="X",
        )


def test_a_failed_pivot_writes_no_file(tmp_path):
    path = tmp_path / "r.xlsx"
    with pytest.raises(PivotValidationError):
        xlpivot.from_dataframe(frame(), path, rows=["Nope"], values={"Units": "sum"})
    assert not path.exists()


def test_text_that_starts_with_equals_stays_text(tmp_path):
    f = pd.DataFrame({"=HYPERLINK(1)": ["=1+1", "-2+3", "@SUM(1)"], "V": [1, 2, 3]})
    path = tmp_path / "r.xlsx"
    xlpivot.from_dataframe(f, path, rows=["=HYPERLINK(1)"], values={"V": "sum"})
    data = openpyxl.load_workbook(path)["Data"]
    assert data["A1"].data_type == "s" and data["A1"].value == "=HYPERLINK(1)"
    assert data["A2"].data_type == "s" and data["A2"].value == "=1+1"
    assert xlpivot.check(path).ok


def test_a_formula_in_a_source_header_is_refused():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "D"
    ws["A1"], ws["B1"], ws["A2"], ws["B2"] = "=1+1", "V", "a", 1
    wb.create_sheet("S")
    with pytest.raises(PivotValidationError, match="is a formula"):
        xlpivot.add(ws, target=wb["S"]["A1"], name="P", rows=["a"], values={"V": "sum"})


@pytest.fixture
def no_seek_target(monkeypatch):
    """Refuse to open the given path as a zip file for writing, as a Unity Catalog volume does."""
    import openpyxl.writer.excel as writer

    real = writer.ZipFile
    blocked: list[str] = []

    def guard(file, *args, **kw):
        if str(file) in blocked:
            raise OSError(5, "Input/output error")
        return real(file, *args, **kw)

    monkeypatch.setattr(writer, "ZipFile", guard)
    return blocked


def test_from_dataframe_saves_through_a_temporary_file(tmp_path, no_seek_target):
    path = tmp_path / "volume.xlsx"
    no_seek_target.append(str(path))
    xlpivot.from_dataframe(frame(), path, rows=["Region"], values={"Units": "sum"})
    assert xlpivot.check(path).ok
    assert not list(tmp_path.glob("*.tmp"))


def test_save_goes_through_a_temporary_file_too(tmp_path, no_seek_target):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    path = tmp_path / "volume.xlsx"
    no_seek_target.append(str(path))
    xlpivot.save(wb, path)
    assert openpyxl.load_workbook(path).active["A1"].value == "x"


def test_a_failed_save_leaves_no_temporary_file(tmp_path, monkeypatch):
    import tempfile

    made = []
    real = tempfile.mkstemp

    def spy(*a, **k):
        fd, name = real(*a, **k)
        made.append(name)
        return fd, name

    monkeypatch.setattr(tempfile, "mkstemp", spy)
    with pytest.raises(OSError):
        xlpivot.save(openpyxl.Workbook(), tmp_path / "missing" / "x.xlsx")
    import os

    assert made and not os.path.exists(made[0])


@pytest.mark.parametrize(
    ("filters", "cell"), [([], "A3"), (["Paid"], "A3"), (["Paid", "Region"], "A4")]
)
def test_default_target_makes_room_for_filters(tmp_path, filters, cell):
    path = tmp_path / "r.xlsx"
    rows = ["Day"] if "Region" in filters else ["Region"]
    info = xlpivot.from_dataframe(
        frame(), path, rows=rows, filters=filters, values={"Units": "sum"}
    )
    assert info.location.split(":")[0] == cell
    ws = openpyxl.load_workbook(path)["Summary"]
    assert [ws.cell(r, 1).value for r in range(1, len(filters) + 1)] == filters
    assert xlpivot.check(path).ok


def test_an_all_empty_row_says_how_to_fix_it(tmp_path):
    import pandas as pd

    frame = pd.DataFrame({"Region": ["East", None, "West"], "Revenue": [1.0, None, 2.0]})
    with pytest.raises(xlpivot.PivotValidationError) as err:
        xlpivot.from_dataframe(
            frame, tmp_path / "a.xlsx", rows=["Region"], values={"Revenue": "sum"}
        )
    text = str(err.value)
    assert "Row 2 of the data has no value in any column" in text
    assert "dropna(how='all')" in text and "Spark" in text
    assert not (tmp_path / "a.xlsx").exists()
    good = frame.dropna(how="all")
    xlpivot.from_dataframe(good, tmp_path / "b.xlsx", rows=["Region"], values={"Revenue": "sum"})
    assert xlpivot.check(tmp_path / "b.xlsx").ok


def test_empty_rows_at_the_end_are_left_out(tmp_path):
    import pandas as pd

    frame = pd.DataFrame(
        {"Region": ["East", "West", None, None], "Revenue": [1.0, 2.0, None, None]}
    )
    xlpivot.from_dataframe(frame, tmp_path / "c.xlsx", rows=["Region"], values={"Revenue": "sum"})
    assert xlpivot.check(tmp_path / "c.xlsx").ok
