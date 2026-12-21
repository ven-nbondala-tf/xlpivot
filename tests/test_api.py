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


def test_add_checks_the_request_first():
    with pytest.raises(PivotValidationError):
        xlpivot.add(None, target="A3", rows=[], values={"Revenue": "sum"}, name="P")


def test_add_and_save_are_not_ready_yet(tmp_path):
    with pytest.raises(NotImplementedError):
        xlpivot.add(None, target="A3", rows=["Region"], values={"Revenue": "sum"}, name="P")
    with pytest.raises(NotImplementedError):
        xlpivot.save(None, tmp_path / "x.xlsx")
    with pytest.raises(NotImplementedError):
        xlpivot.check(tmp_path / "x.xlsx")
