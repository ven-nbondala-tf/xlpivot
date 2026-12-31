"""Every public parameter of the public functions is described in its docstring.

An agent or a notebook user reads ``help(xlpivot.add)``, not the README, so a new option that is
missing from the docstring is a bug.
"""

import inspect
import re

import pytest

import xlpivot

FUNCTIONS = [
    xlpivot.add,
    xlpivot.from_dataframe,
    xlpivot.from_spark,
    xlpivot.build_report,
    xlpivot.save,
    xlpivot.refresh,
    xlpivot.check,
]


@pytest.mark.parametrize("func", FUNCTIONS, ids=lambda f: f.__name__)
def test_every_parameter_is_in_the_docstring(func):
    doc = inspect.getdoc(func) or ""
    for name, param in inspect.signature(func).parameters.items():
        label = f"**{name}" if param.kind is inspect.Parameter.VAR_KEYWORD else name
        pattern = rf"^{re.escape(label)}( : |$)"
        assert re.search(pattern, doc, re.M), f"{func.__name__} does not describe {label!r}"


@pytest.mark.parametrize("func", FUNCTIONS, ids=lambda f: f.__name__)
def test_docstring_has_returns_errors_and_an_example(func):
    doc = inspect.getdoc(func) or ""
    for section in ("Parameters", "Returns", "Raises", "Examples"):
        assert re.search(rf"^{section}\n-+$", doc, re.M), f"{func.__name__} lacks {section}"


def test_documented_defaults_match_the_signature():
    doc = inspect.getdoc(xlpivot.add) or ""
    for name, param in inspect.signature(xlpivot.add).parameters.items():
        if param.default is inspect.Parameter.empty or param.default is None:
            continue
        shown = repr(param.default).replace("'", '"')
        line = re.search(rf"^{name} : .*$", doc, re.M)
        assert line and f"default {shown}" in line[0], f"{name}: default {shown} not documented"
