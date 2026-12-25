"""Inputs that must be refused, or accepted in any form, as set out in the 0.6.1 audit."""

import io
import math
import os
import zipfile

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot import PivotFileError, PivotValidationError, UnsupportedPivotFeature

V1 = {"Revenue": "sum"}


def add(wb=None, **kw):
    wb = wb or workbook()
    opts = {"rows": ["Region"], "values": V1, "name": "P", **kw}
    return wb, xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], **opts)


def test_a_target_in_another_workbook_is_refused():
    wb = workbook()
    other = workbook()
    with pytest.raises(PivotValidationError, match="same workbook as the source"):
        xlpivot.add(wb["Data"], target=other["Summary"]["A3"], rows=["Region"], values=V1, name="P")
    with pytest.raises(PivotValidationError, match="same workbook as the source"):
        xlpivot.add(
            (wb["Data"], "A1:F13"),
            target=other["Summary"]["A3"],
            rows=["Region"],
            values=V1,
            name="P",
        )


@pytest.mark.parametrize(
    "name", ["x" * 32, "a[b", "a]b", "a:b", "a*b", "a?b", "a/b", "a\\b", "'a", "a'", "", "History"]
)
def test_sheet_names_excel_cannot_open_are_refused(name, tmp_path):
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame({"R": ["a", "b"], "V": [1, 2]})
    for key in ("data_sheet", "pivot_sheet"):
        with pytest.raises(PivotValidationError, match=key):
            xlpivot.from_dataframe(
                frame, tmp_path / "o.xlsx", rows=["R"], values={"V": "sum"}, **{key: name}
            )
    assert not (tmp_path / "o.xlsx").exists()


def test_sheet_names_that_differ_only_in_case_are_the_same_sheet(tmp_path):
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame({"R": ["a"], "V": [1]})
    with pytest.raises(PivotValidationError, match="different sheets"):
        xlpivot.from_dataframe(
            frame,
            tmp_path / "o.xlsx",
            rows=["R"],
            values={"V": "sum"},
            data_sheet="Sales",
            pivot_sheet="sales",
        )


@pytest.mark.parametrize(
    "option",
    [
        "grand_total_row",
        "grand_total_column",
        "classic",
        "values_on_rows",
        "repeat_item_labels",
        "refresh_on_open",
    ],
)
@pytest.mark.parametrize("value", ["no", "yes", 1, 0, None, "False"])
def test_on_off_options_take_only_true_or_false(option, value):
    with pytest.raises(PivotValidationError, match=f"{option} must be True or False"):
        add(**{option: value})


def test_numpy_booleans_are_accepted_for_on_off_options():
    np = pytest.importorskip("numpy")
    wb, _info = add(grand_total_row=np.bool_(False), grand_total_column=np.bool_(True))
    ws = wb["Summary"]
    assert ws["A7"].value != "Grand Total"  # the grand total row is off


def test_refresh_with_no_pivots_copies_the_file(tmp_path):
    src = tmp_path / "plain.xlsx"
    workbook().save(src)
    out = tmp_path / "copy.xlsx"
    report = xlpivot.refresh(src, out)
    assert report.pivots == [] and out.read_bytes() == src.read_bytes()
    assert xlpivot.refresh(src).pivots == []  # in place: nothing to do, nothing written


def test_refresh_checks_the_output_path_before_it_works(tmp_path):
    src = tmp_path / "s.xlsx"
    wb, _info = add()
    wb.save(src)
    before = src.read_bytes()
    folder = tmp_path / "adir.xlsx"
    folder.mkdir()
    with pytest.raises(PivotValidationError, match="is a folder"):
        xlpivot.refresh(src, folder)
    with pytest.raises(PivotValidationError, match="folder for the output file"):
        xlpivot.refresh(src, tmp_path / "nope" / "x.xlsx")
    assert src.read_bytes() == before


def test_bad_files_raise_a_pivot_error_with_a_plain_message(tmp_path):
    (tmp_path / "notx.xlsx").write_text("hello")
    (tmp_path / "empty.xlsx").write_bytes(b"")
    (tmp_path / "adir.xlsx").mkdir()
    for name, words in (
        ("notx.xlsx", "not an Excel workbook"),
        ("empty.xlsx", "not an Excel"),
        ("adir.xlsx", "is a folder"),
    ):
        for call in (xlpivot.check, xlpivot.refresh):
            with pytest.raises(PivotFileError, match=words):
                call(tmp_path / name)
    with pytest.raises(FileNotFoundError):
        xlpivot.check(tmp_path / "missing.xlsx")


def test_the_cli_says_the_same_for_a_folder(tmp_path, capsys):
    from xlpivot.cli import main

    (tmp_path / "adir.xlsx").mkdir()
    assert main(["check", str(tmp_path / "adir.xlsx")]) == 2
    assert "is a folder" in capsys.readouterr().err + ""


@pytest.mark.parametrize("symbol", ["", "  ", None, 5, "€" * 20, 'a"b', "a\nb"])
def test_currency_symbol_is_validated(symbol):
    with pytest.raises(PivotValidationError, match="currency symbol"):
        add(values={"Revenue": ("sum", "currency")}, currency_symbol=symbol)


def test_a_good_currency_symbol_still_works():
    wb, _info = add(values={"Revenue": ("sum", "currency")}, currency_symbol="EUR ")
    assert wb["Summary"]["B4"].number_format == '"EUR "#,##0.00'


@pytest.mark.parametrize("option", ["columns", "filters"])
def test_none_for_a_field_list_gets_a_plain_message(option):
    with pytest.raises(PivotValidationError, match=f"{option} must be a list of field names"):
        add(**{option: None})


def test_style_none_and_an_empty_subtotal_position_are_refused():
    with pytest.raises(PivotValidationError, match="Unknown pivot style"):
        add(style=None)
    with pytest.raises(PivotValidationError, match="subtotal_position must be"):
        add(subtotal_position="")


def test_save_needs_a_workbook(tmp_path):
    with pytest.raises(PivotValidationError, match="openpyxl Workbook"):
        xlpivot.save(None, tmp_path / "x.xlsx")


def test_keyword_options_accept_any_case():
    wb, _ = add(layout="Outline", subtotal_position="TOP", style="pivotstylemedium9")
    buf = io.BytesIO()
    wb.save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    assert 'name="PivotStyleMedium9"' in xml
    add(layout="TABULAR", subtotal_function="DEFAULT")
    add(sort={"Region": "DESC"})


def test_the_text_format_is_refused_for_totals():
    with pytest.raises(PivotValidationError, match="text format"):
        add(values={"Revenue": ("sum", "@")})


def test_permanent_refusals_do_not_say_yet():
    wb = workbook()
    wb["Data"]["E3"] = "=1+1"
    with pytest.raises(UnsupportedPivotFeature) as formulas:
        add(wb)
    assert "formulas in the source" in str(formulas.value) and "yet" not in str(formulas.value)
    wb = workbook()
    wb["Data"]["E3"] = "x" * 300
    with pytest.raises(UnsupportedPivotFeature) as long_text:
        add(wb)
    assert " yet." not in str(long_text.value)
    wb = workbook()
    for r in range(2, 14):
        wb["Data"].cell(r, 3).value = r % 2 == 0
    with pytest.raises(UnsupportedPivotFeature) as boolean:
        add(wb, rows=["Region"], values={"Channel": "sum"})
    assert " yet." not in str(boolean.value)
    wb = workbook()
    wb["Data"]["D3"] = __import__("datetime").time(1, 2)
    with pytest.raises(UnsupportedPivotFeature) as roadmap:
        add(wb)
    assert "time or duration values" in str(roadmap.value) and " yet." in str(roadmap.value)


def test_a_float_total_does_not_depend_on_the_order_of_the_rows(tmp_path):
    values = [0.1] * 10 + [1e16, 1.0, 1.0, -1e16]
    rows = [["East", "Q1", "Online", "Widget", v, 1] for v in values]
    wb = workbook(rows)
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], rows=["Region"], values=V1, name="P")
    assert wb["Summary"]["B4"].value == math.fsum(values)
    path = tmp_path / "f.xlsx"
    wb.save(path)
    before = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    xlpivot.refresh(path)
    after = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert before == after
    reversed_wb = workbook(rows[::-1])
    xlpivot.add(
        reversed_wb["Data"],
        target=reversed_wb["Summary"]["A3"],
        rows=["Region"],
        values=V1,
        name="P",
    )
    assert reversed_wb["Summary"]["B4"].value == wb["Summary"]["B4"].value


def test_the_rows_below_note_names_the_real_file(tmp_path):
    from test_refresh import build, grow

    path = build(tmp_path)
    grow(path)
    notes = " ".join(xlpivot.check(path).pivots[0].notes)
    assert f"xlpivot refresh {path}" in notes and "FILE" not in notes
    spaced = tmp_path / "my report.xlsx"
    os.replace(path, spaced)
    assert f"xlpivot refresh '{spaced}'" in " ".join(xlpivot.check(spaced).pivots[0].notes)
