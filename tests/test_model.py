import pytest

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature
from xlpivot.model import build_spec


def good(**over):
    args = {"name": "Sales", "rows": ["Region"], "values": {"Revenue": "sum"}}
    args.update(over)
    return build_spec(**args)


def test_builds_a_spec():
    spec = good(columns=["Quarter"], filters=["Channel"])
    assert spec.fields() == ("Region", "Quarter", "Channel", "Revenue")
    assert spec.values == (("Revenue", "sum"),)


def test_aggregation_is_case_insensitive():
    assert good(values={"Revenue": "SUM"}).values == (("Revenue", "sum"),)


def test_rows_as_one_string_is_rejected():
    with pytest.raises(PivotValidationError, match="list of field names"):
        good(rows="Region")


@pytest.mark.parametrize("name", ["", "   "])
def test_name_is_required(name):
    with pytest.raises(PivotValidationError, match="needs a name"):
        good(name=name)


def test_name_length_limit():
    with pytest.raises(PivotValidationError, match="255"):
        good(name="x" * 256)


def test_needs_a_row_field():
    with pytest.raises(PivotValidationError, match="at least one row field"):
        good(rows=[], columns=[])


def test_needs_values():
    with pytest.raises(PivotValidationError, match="value field"):
        good(values={})


def test_field_on_two_axes_is_rejected():
    with pytest.raises(PivotValidationError, match="Region"):
        good(columns=["Region"])


def test_unknown_aggregation():
    with pytest.raises(PivotValidationError, match="Unknown aggregation"):
        good(values={"Revenue": "median"})


def test_unsupported_aggregation_names_the_feature():
    with pytest.raises(UnsupportedPivotFeature, match="stddev"):
        good(values={"Revenue": "stddev"})


@pytest.mark.parametrize(
    ("kw", "feature"),
    [
        (
            {"rows": ["Region", "Product", "Channel", "Quarter"]},
            "more than three row fields",
        ),
        ({"columns": ["Quarter", "Channel", "Product"]}, "more than two column fields"),
        ({"filters": ["Quarter", "Channel", "Product"]}, "more than two filter fields"),
        (
            {
                "values": {
                    "Revenue": "sum",
                    "Units": "sum",
                    "Product": "count",
                    "Channel": "count",
                    "Quarter": "count",
                }
            },
            "more than four value fields",
        ),
        ({"values_on_rows": True}, "values_on_rows other than"),
        (
            {"rows": [], "columns": ["Quarter"], "values": {"Revenue": "sum", "Units": "sum"}},
            "no row fields",
        ),
        ({"values": {"Region": "count"}}, "also as a value"),
    ],
)
def test_layouts_not_checked_against_excel_are_refused(kw, feature):
    with pytest.raises(UnsupportedPivotFeature, match=feature):
        good(**kw)


@pytest.mark.parametrize(
    "style", ["Fancy", "PivotStyleLight0", "PivotStyleDark29", "pivotstylelight1"]
)
def test_unknown_style(style):
    with pytest.raises(PivotValidationError, match="Unknown pivot style"):
        good(style=style)


def test_known_style():
    assert good(style="PivotStyleDark28").style == "PivotStyleDark28"


def test_captions():
    spec = good(values={"Revenue": "average"})
    assert spec.caption(0) == "Average of Revenue"


def test_subtotal_function_default_only():
    assert good(subtotal_function="default")
    with pytest.raises(UnsupportedPivotFeature, match="subtotal_function='sum'"):
        good(subtotal_function="sum")
    with pytest.raises(PivotValidationError):
        good(subtotal_function="nonsense")
