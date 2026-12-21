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


def test_needs_rows_or_columns():
    with pytest.raises(PivotValidationError, match="row field or column field"):
        good(rows=[])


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
