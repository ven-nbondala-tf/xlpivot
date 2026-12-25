"""Number formats on value fields."""

import io
import re
import zipfile

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot.errors import PivotValidationError


def build(values, **kw):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values=values, **kw
    )
    buf = io.BytesIO()
    wb.save(buf)
    return wb, buf.getvalue()


def table_xml(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return z.read("xl/pivotTables/pivotTable1.xml").decode()


@pytest.mark.parametrize(
    ("spec", "code"),
    [
        (("sum", "currency"), '"$"#,##0.00'),
        (("sum", "number"), "#,##0"),
        (("sum", "number2"), "#,##0.00"),
        (("sum", "percent"), "0.0%"),
        (("sum", "0.000"), "0.000"),
        (("sum", {"number_format": "[Red]0"}), "[Red]0"),
    ],
)
def test_formats_reach_cells_and_xml(spec, code):
    wb, data = build({"Revenue": spec})
    assert wb["Summary"]["B4"].number_format == code
    assert wb["Summary"]["B7"].number_format == code  # grand total
    assert "numFmtId=" in re.search(r"<dataField [^>]*>", table_xml(data)).group(0)
    back = openpyxl.load_workbook(io.BytesIO(data))
    assert back["Summary"]["B4"].number_format == code


def test_currency_symbol():
    wb, _ = build({"Revenue": ("sum", "currency")}, currency_symbol="€")
    assert wb["Summary"]["B4"].number_format == '"€"#,##0.00'


def test_list_form_and_mixed():
    wb, _ = build([("Revenue", "sum", "currency"), ("Revenue", "count")])
    assert wb["Summary"]["B4"].number_format == '"$"#,##0.00'
    assert wb["Summary"]["C4"].number_format == "General"


def test_no_format_unchanged():
    _, data = build({"Revenue": "sum"})
    assert "numFmtId" not in re.search(r"<dataField [^>]*>", table_xml(data)).group(0)


def test_bad_format():
    with pytest.raises(PivotValidationError):
        build({"Revenue": ("sum", "")})
    with pytest.raises(PivotValidationError):
        build({"Revenue": ("sum", {"colour": "red"})})
    with pytest.raises(PivotValidationError):
        build({"Revenue": ("sum", "currency")}, currency_symbol='"')


@pytest.mark.parametrize(
    ("spec", "canonical"),
    [
        ("Currency", "currency"),
        ("PERCENT", "percent"),
        (" Number2 ", "number2"),
        ("General", "General"),
        ("0.00", "0.00"),
        ('"$"#,##0.00', "currency"),
    ],
)
def test_shortcuts_ignore_case_and_real_formats_still_pass(spec, canonical):
    wb, data = build({"Revenue": ("sum", spec)})
    wb2, data2 = build({"Revenue": ("sum", canonical)})
    assert table_xml(data) == table_xml(data2)
    assert wb["Summary"]["B4"].number_format == wb2["Summary"]["B4"].number_format


@pytest.mark.parametrize(
    ("spec", "hint"),
    [("money", None), ("curency", "currency"), ("yyyy", None), ("per cent", "percent")],
)
def test_letters_only_format_is_refused_with_a_hint(spec, hint):
    with pytest.raises(PivotValidationError, match="not a number format shortcut") as err:
        build({"Revenue": ("sum", spec)})
    if hint:
        assert f"Did you mean '{hint}'" in str(err.value)


@pytest.mark.parametrize(
    ("spec", "hint"),
    [
        ("number 2", "number2"),
        ("currency2", "currency"),
        ("dd/mm/yyyy", None),
        ("h:mm", None),
        ("0.00 AM/PM", None),
        ("0 A/P", None),
        ("percent%", "percent"),
    ],
)
def test_formats_with_date_codes_or_stray_letters_are_refused(spec, hint):
    with pytest.raises(PivotValidationError, match="not a number format shortcut") as err:
        build({"Revenue": ("sum", spec)})
    if hint:
        assert f"Did you mean '{hint}'" in str(err.value)


@pytest.mark.parametrize(
    "spec",
    [
        '0.0 "units"',
        "[Red]#,##0",
        "[$€-x-euro2] #,##0.00",
        '[>=100]"big" 0;0',
        '"day" 0',
        "0.00E+00",
        "@",
        "General",
        r"0\d",
    ],
)
def test_real_numeric_formats_are_accepted(spec):
    _, data = build({"Revenue": ("sum", spec)})
    assert "numFmtId" in table_xml(data)


@pytest.mark.parametrize(
    "spec", ["General;[Red]-General", "General;-General;0", '0.0;"none";General']
)
def test_general_is_allowed_inside_a_format(spec):
    _, data = build({"Revenue": ("sum", spec)})
    assert "numFmtId" in table_xml(data)
