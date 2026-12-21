import pytest

import xlpivot
from xlpivot.errors import PivotError, PivotValidationError, UnsupportedPivotFeature


def test_version():
    assert xlpivot.__version__


def test_error_hierarchy():
    assert issubclass(PivotValidationError, PivotError)
    assert issubclass(PivotValidationError, ValueError)
    assert issubclass(UnsupportedPivotFeature, PivotError)


def test_unsupported_message_is_plain():
    err = UnsupportedPivotFeature("calculated fields", "Add the column to the source instead.")
    assert str(err) == (
        "xlpivot does not support calculated fields yet. Add the column to the source instead."
    )
    assert err.feature == "calculated fields"


def test_unsupported_message_without_hint():
    assert str(UnsupportedPivotFeature("slicers")) == "xlpivot does not support slicers yet."


def test_add_checks_the_request_before_reading_anything():
    with pytest.raises(PivotValidationError):
        xlpivot.add(None, target="A3", rows=[], values={"Revenue": "sum"}, name="P")
