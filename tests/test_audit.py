"""Random pivots, an independent calculation, a table of bad arguments.

A short run with a fixed seed is part of every test run. ``XLPIVOT_LONG=1`` runs 2,000 pivots,
and ``XLPIVOT_LIBREOFFICE=1`` also sends 200 of them through LibreOffice. The scheduled workflow
sets both.
"""

import os
import shutil

import pytest
from audit_support import (
    VALID,
    bad_arguments,
    fuzz,
    fuzz_dashboards,
    fuzz_several,
    fuzz_sorting,
    libreoffice_differences,
    oracle,
)

LONG = os.environ.get("XLPIVOT_LONG") == "1"
SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")


def show(items):
    return "\n".join(str(i)[:400] for i in items[:5])


def test_random_pivots_stay_current_through_refresh_and_resave(tmp_path):
    result = fuzz(100, 7, tmp_path)
    assert not result["bugs"], show(result["bugs"])
    assert len(result["ok"]) >= 20


def test_several_pivots_on_one_source_with_mixed_grouping_match_each_alone(tmp_path):
    result = fuzz_several(40, 5, tmp_path)
    assert not result["bugs"], show(result["bugs"])
    assert len(result["ok"]) >= 10 and result["grouped"] >= 3, result["grouped"]


def test_random_dashboards_have_true_tiles_one_cache_and_survive_refresh(tmp_path):
    result = fuzz_dashboards(25, 3, tmp_path)
    assert not result["bugs"], show(result["bugs"])
    assert len(result["ok"]) >= 20


def test_random_pivots_match_an_independent_calculation(tmp_path):
    result = fuzz(100, 11, tmp_path)
    assert not result["bugs"], show(result["bugs"])
    assert not oracle(result["ok"]), show(oracle(result["ok"]))


def test_random_sorted_pivots_are_in_order_and_stay_sorted(tmp_path):
    result = fuzz_sorting(60, 5, tmp_path)
    assert not result["bugs"], show(result["bugs"])
    assert result["ok"] >= 20


def test_bad_arguments_get_a_pivot_error_and_nothing_is_silently_accepted(tmp_path):
    rows = bad_arguments(tmp_path)
    assert len(rows) > 100
    allowed_not_pivot = {
        ("check None", "typeerr"), ("refresh None", "typeerr"),
        ("check int", "typeerr"), ("refresh int", "typeerr"),
        ("from_dataframe unknown option", "typeerr"),
        ("check missing", "not-found"), ("refresh missing", "not-found"),
        ("save to missing dir", "not-found"),
    }  # fmt: skip
    problems = []
    for outcome, label, message in rows:
        if outcome == "pivoterror":
            continue
        if (label, outcome) in allowed_not_pivot:
            continue
        if label == "refresh no pivots" and outcome == "ACCEPTED":
            continue
        if label.startswith("valid ") and outcome == "ACCEPTED":
            key, value = label[len("valid ") :].split("=", 1)
            assert (key, value) in VALID
            continue
        problems.append((outcome, label, message))
    assert not problems, show(problems)


@pytest.mark.skipif(not LONG, reason="long run: set XLPIVOT_LONG=1")
@pytest.mark.parametrize("seed", range(20, 30))
def test_long_random_run(seed, tmp_path):
    result = fuzz(200, seed, tmp_path)
    assert not result["bugs"], show(result["bugs"])
    assert not oracle(result["ok"]), show(oracle(result["ok"]))
    several = fuzz_several(60, seed, tmp_path)
    assert not several["bugs"], show(several["bugs"])
    dashboards = fuzz_dashboards(40, seed, tmp_path)
    assert not dashboards["bugs"], show(dashboards["bugs"])
    sorted_result = fuzz_sorting(100, seed, tmp_path)
    assert not sorted_result["bugs"], show(sorted_result["bugs"])


@pytest.mark.skipif(
    not (LONG and SOFFICE and os.environ.get("XLPIVOT_LIBREOFFICE") == "1"),
    reason="needs XLPIVOT_LONG=1, XLPIVOT_LIBREOFFICE=1 and LibreOffice",
)
def test_long_run_numbers_match_libreoffice(tmp_path):
    result = fuzz(550, 99, tmp_path, formats=False)
    assert not result["bugs"], show(result["bugs"])
    differ, compared = libreoffice_differences(result["ok"][:500], SOFFICE, tmp_path)
    assert compared >= 100, compared
    assert not differ, show(differ)


def test_random_charts_and_slicers_stay_whole_after_three_kinds_of_refresh(tmp_path):
    from audit_support import fuzz_charts_slicers

    result = fuzz_charts_slicers(15, 11, tmp_path)
    assert result["bugs"] == []
    assert len(result["refreshed"]) >= 3 * len(result["ok"]) - 3
