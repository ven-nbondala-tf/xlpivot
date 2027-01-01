"""The ``xlpivot`` command: build, check and refresh pivot tables from a shell or a CI job.

Exit codes: 0 when every pivot is current (check, build) or refreshed (refresh), 1 when any pivot
is stale, not checked or not refreshed, 2 when a file could not be read or an option is wrong.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import zipfile
from collections.abc import Sequence
from typing import Any

from xlpivot import __version__
from xlpivot.check import CheckReport, check
from xlpivot.errors import PivotError, PivotValidationError
from xlpivot.frame import write_pivot_workbook
from xlpivot.refresh import RefreshReport, refresh
from xlpivot.report import build_report, is_spec_file
from xlpivot.sources import read_file

OK, NOT_OK, ERROR = 0, 1, 2


def main(argv: Sequence[str] | None = None) -> int:
    """Run the command and return the exit code."""
    parser = _parser()
    args = parser.parse_args(argv)
    if args.command == "check":
        return _run_check(args)
    if args.command == "build":
        return _run_build(args)
    return _run_refresh(args)


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlpivot",
        description="Build, check and refresh the pivot tables of Excel files, without Excel.",
        epilog="Exit codes: 0 all pivots current or refreshed, 1 a pivot is stale, not checked "
        "or not refreshed, 2 an error.",
    )
    parser.add_argument("--version", action="version", version=f"xlpivot {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    _add_build(sub)
    one = sub.add_parser("check", help="compare each pivot's stored numbers with its source")
    one.add_argument("files", nargs="+", metavar="FILE", help=".xlsx files to check")
    one.add_argument(
        "--strict",
        action="store_true",
        help="also exit 1 when a report has a warning, such as rows below the saved source range",
    )
    one.add_argument("--json", action="store_true", help="print the result as JSON")

    two = sub.add_parser("refresh", help="recalculate each pivot from its current source")
    two.add_argument("file", metavar="FILE", help=".xlsx file to refresh")
    two.add_argument("--out", metavar="OUT", help="write the result here instead of FILE")
    two.add_argument(
        "--no-extend",
        action="store_true",
        help="keep the source range as it is, even if rows were added or removed",
    )
    two.add_argument("--json", action="store_true", help="print the result as JSON")
    return parser


BUILD_EXAMPLE = """examples:
  xlpivot build sales.csv --rows Region --columns Quarter \\
      --values Revenue:sum:currency -o report.xlsx
  xlpivot build usage.parquet --rows Workspace --values Cost:sum:currency,DBUs:sum -o cost.xlsx
  xlpivot build orders.xlsx --sheet Orders --rows Region,Product --values Revenue:sum -o out.xlsx
  xlpivot build sales.csv --parse-dates Date --rows Date --group-dates Date:years,months \\
      --values Revenue:sum -o by-month.xlsx
  xlpivot build sales.csv --rows Region --values Revenue:sum --sort Region:desc \\
      --show-as Revenue:percent_of_total -o share.xlsx
  xlpivot build report.yml          # a whole report from a spec file (needs xlpivot[yaml])

--values takes FIELD:FUNCTION[:FORMAT] items separated by commas. FUNCTION is sum, count, average,
min or max. FORMAT is a shortcut (currency, number, number2, percent, integer) or an Excel number
format. A format that holds a comma goes in a repeated --value instead:
  --value "Revenue:sum:#,##0.0"
Field names that hold a comma or a colon need the Python API.

exit codes: 0 the file was built and its pivot is current, 1 it was built but a pivot is not
current, 2 an error (nothing is written)."""


def _add_build(sub: Any) -> None:
    b = sub.add_parser(
        "build",
        help="build a pivot table from a .csv, .parquet or .xlsx file",
        description="Read a .csv, .parquet or .xlsx file and write a workbook with the data and "
        "one native pivot table.",
        epilog=BUILD_EXAMPLE,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    b.add_argument(
        "source",
        metavar="SOURCE",
        help=".csv, .parquet (needs xlpivot[parquet]) or .xlsx; or a .yml spec file for a whole "
        "report (needs xlpivot[yaml])",
    )
    b.add_argument(
        "-o",
        "--out",
        metavar="OUT",
        help=".xlsx file to write (required for a data file; with a spec file it replaces "
        "output in the spec)",
    )
    b.add_argument(
        "--allow-outside-base",
        action="store_true",
        help="spec file only: allow source paths and output outside the spec's folder",
    )
    b.add_argument("--sheet", help="sheet to read from an .xlsx source (default: the first)")
    b.add_argument("--rows", default="", metavar="FIELDS", help="row fields, comma separated")
    b.add_argument("--columns", default="", metavar="FIELDS", help="column fields, comma separated")
    b.add_argument("--filters", default="", metavar="FIELDS", help="filter fields, comma separated")
    b.add_argument(
        "--values",
        default="",
        metavar="FIELD:FUNC[:FORMAT],...",
        help="value fields, comma separated",
    )
    b.add_argument(
        "--value",
        action="append",
        default=[],
        metavar="FIELD:FUNC[:FORMAT]",
        help="one value field; repeat it",
    )
    b.add_argument(
        "--layout", choices=["compact", "outline", "tabular", "classic"], default="compact",
        help="pivot layout (default: compact)",
    )  # fmt: skip
    b.add_argument("--sort", default="", metavar="FIELD:asc|desc,...", help="sort fields by name")
    b.add_argument(
        "--sort-by-value",
        default="",
        metavar="FIELD:asc|desc,...",
        help="sort fields by their total",
    )
    b.add_argument(
        "--group-dates", default="", metavar="FIELD:years,quarters,months",
        help="group a date field; the levels follow the colon",
    )  # fmt: skip
    b.add_argument(
        "--show-as", default="", metavar="FIELD:KIND,...",
        help="show values as percent_of_total, percent_of_column or percent_of_row",
    )  # fmt: skip
    b.add_argument(
        "--filter-value", action="append", default=[], metavar="FIELD=ITEM[,ITEM]",
        help="show only these items of a filter field, for example Entity=US,UK (repeatable)",
    )  # fmt: skip
    b.add_argument(
        "--hide", action="append", default=[], metavar="FIELD=ITEM[,ITEM]",
        help="hide these items of a row or column field, for example Account=7400 (repeatable)",
    )  # fmt: skip
    b.add_argument(
        "--no-subtotals", nargs="?", const="*", default=None, metavar="FIELDS",
        help="turn subtotals off for the fields given (comma separated), or for all",
    )  # fmt: skip
    b.add_argument("--no-grand-total-row", action="store_true", help="no grand total row")
    b.add_argument("--no-grand-total-column", action="store_true", help="no grand total column")
    b.add_argument("--values-on-rows", action="store_true", help="put the value names on the rows")
    b.add_argument("--repeat-item-labels", action="store_true", help="repeat item labels")
    b.add_argument(
        "--subtotal-position", choices=["top", "bottom"], help="subtotals above or below"
    )
    b.add_argument(
        "--refresh-on-open", action="store_true", help="refresh the pivot when Excel opens it"
    )
    b.add_argument("--no-autofit", action="store_true", help="leave the column widths alone")
    b.add_argument(
        "--parse-dates",
        default="",
        metavar="FIELDS",
        help="CSV columns that hold dates, comma separated",
    )
    b.add_argument("--name", default="Pivot", help="pivot table name (default: Pivot)")
    b.add_argument("--data-sheet", default="Data", help="sheet that holds the data (default: Data)")
    b.add_argument(
        "--pivot-sheet", default="Summary", help="sheet that holds the pivot (default: Summary)"
    )
    b.add_argument("--target", help="top-left cell of the pivot (default: A3)")
    b.add_argument("--style", help="pivot style, for example PivotStyleMedium9")
    b.add_argument("--currency-symbol", help="symbol for the currency shortcut (default: $)")
    b.add_argument("--row-header-caption", help="caption of the row labels header (compact)")
    b.add_argument("--column-header-caption", help="caption of the column labels header (compact)")
    b.add_argument("--json", action="store_true", help="print the result as JSON")


def _fields(text: str) -> list[str]:
    return [f.strip() for f in text.split(",") if f.strip()]


def _pairs(option: str, text: str, allowed: dict[str, str]) -> dict[str, str]:
    out: dict[str, str] = {}
    for item in _fields(text):
        field, sep, word = item.rpartition(":")
        if not sep or not field or word.lower() not in allowed:
            raise PivotValidationError(
                f"{option} takes FIELD:{'|'.join(sorted(set(allowed)))}, found {item!r}."
            )
        out[field] = allowed[word.lower()]
    return out


def _items_of(option: str, given: list[str]) -> dict[str, list[str]]:
    """``FIELD=ITEM,ITEM`` arguments as a mapping of field to items."""
    out: dict[str, list[str]] = {}
    for text in given:
        name, sep, items = text.partition("=")
        chosen = _fields(items)
        if not sep or not name.strip() or not chosen:
            raise PivotValidationError(f"{option} takes FIELD=ITEM[,ITEM], found {text!r}.")
        out.setdefault(name.strip(), []).extend(chosen)
    return out


def _build_options(args: argparse.Namespace) -> dict[str, Any]:
    items = [*_fields(args.values), *args.value]
    values: list[tuple[Any, ...]] = []
    for item in items:
        parts = item.split(":", 2)
        if not parts[0]:
            raise PivotValidationError(f"--values takes FIELD:FUNCTION[:FORMAT], found {item!r}.")
        values.append((parts[0], parts[1] if len(parts) > 1 else "sum", *parts[2:]))
    if not values:
        raise PivotValidationError(
            "Give at least one value field, for example --values Revenue:sum."
        )
    ways = {
        "asc": "ascending",
        "ascending": "ascending",
        "desc": "descending",
        "descending": "descending",
    }
    kw: dict[str, Any] = {
        "values": values,
        "rows": _fields(args.rows),
        "columns": _fields(args.columns),
        "filters": _fields(args.filters),
        "name": args.name,
        "data_sheet": args.data_sheet,
        "pivot_sheet": args.pivot_sheet,
        "target": args.target,
        "layout": "tabular" if args.layout == "classic" else args.layout,
        "classic": args.layout == "classic",
        "grand_total_row": not args.no_grand_total_row,
        "grand_total_column": not args.no_grand_total_column,
        "values_on_rows": args.values_on_rows,
        "repeat_item_labels": args.repeat_item_labels,
        "refresh_on_open": args.refresh_on_open,
        "autofit": not args.no_autofit,
    }
    if args.sort:
        kw["sort"] = _pairs("--sort", args.sort, ways)
    if args.sort_by_value:
        kw["sort_by_value"] = _pairs("--sort-by-value", args.sort_by_value, ways)
    if args.show_as:
        kinds = {k: k for k in ("percent_of_total", "percent_of_column", "percent_of_row")}
        kw["show_values_as"] = _pairs("--show-as", args.show_as, kinds)
    for option, key, given in (
        ("--filter-value", "filter_values", args.filter_value),
        ("--hide", "hide_items", args.hide),
    ):
        if given:
            kw[key] = _items_of(option, given)
    if args.group_dates:
        field, sep, levels = args.group_dates.rpartition(":")
        if not sep or not field or not _fields(levels):
            raise PivotValidationError("--group-dates takes FIELD:years,quarters,months.")
        kw["group_dates"] = {field: _fields(levels)}
    if args.no_subtotals is not None:
        if args.no_subtotals == "*":
            kw["subtotals"] = False
        else:
            kw["subtotals"] = {f: False for f in _fields(args.no_subtotals)}
    for key in (
        "subtotal_position",
        "style",
        "currency_symbol",
        "row_header_caption",
        "column_header_caption",
    ):
        if getattr(args, key) is not None:
            kw[key] = getattr(args, key)
    return kw


def _run_report(args: argparse.Namespace) -> int:
    base = _parser().parse_args(["build", "x", "-o", "y"])
    given = [
        "--" + key.replace("_", "-")
        for key, value in vars(args).items()
        if key not in ("command", "source", "out", "json", "allow_outside_base")
        and value != getattr(base, key)
    ]
    try:
        if given:
            raise PivotValidationError(
                f"With a spec file only -o and --json apply, not {', '.join(given)}. "
                "Put the pivot options in the spec."
            )
        if args.out:
            problem = _output_problem(None, args.out)
            if problem:
                raise PivotValidationError(problem)
        info = build_report(args.source, out=args.out, allow_outside_base=args.allow_outside_base)
        report = check(info.out)
    except Exception as why:  # noqa: BLE001 - any failure is exit code 2, never 1
        if args.json:
            print(json.dumps({"ok": False, "error": _reason(why)}, indent=2))
        else:
            print(f"{args.source}: error: {_reason(why)}", file=sys.stderr)
        return ERROR
    if args.json:
        print(json.dumps({"out": info.out, "sheets": info.sheets, "rows": info.rows,
                          "pivots": [vars(p) for p in info.pivots],
                          **_check_json(report, report.ok)}, indent=2))  # fmt: skip
    else:
        count = len(info.pivots)
        print(f"Wrote {info.out}: {count} pivot{'s' if count != 1 else ''} on {len(info.sheets)} "
              f"sheet{'s' if len(info.sheets) != 1 else ''}.")  # fmt: skip
        print(report)
    return OK if report.ok else NOT_OK


def _output_problem(source: str | None, out: str) -> str | None:
    """Why ``-o`` cannot be used, or None. Checked before anything is written."""
    if not out.lower().endswith(".xlsx"):
        return f"-o must be a file name ending in .xlsx, found {out!r}. It always writes Excel."
    if source is not None and os.path.realpath(source) == os.path.realpath(out):
        return f"-o {out!r} is the source file. Choose another name, so it is not replaced."
    if source is not None and os.path.exists(source) and os.path.exists(out):
        if os.path.samefile(source, out):  # a hard link or another spelling of the same file
            return f"-o {out!r} is the source file. Choose another name, so it is not replaced."
    return None


def _run_build(args: argparse.Namespace) -> int:
    if is_spec_file(args.source):
        return _run_report(args)
    if not args.out:
        print("xlpivot build: error: -o/--out is required for a data file", file=sys.stderr)
        return ERROR
    replaced = os.path.exists(args.out)
    try:
        problem = _output_problem(args.source, args.out)
        if problem:
            raise PivotValidationError(problem)
        heads, table, date_only = read_file(
            args.source, sheet=args.sheet, parse_dates=_fields(args.parse_dates)
        )
        info = write_pivot_workbook(heads, table, date_only, args.out, **_build_options(args))
        report = check(args.out)
    except Exception as why:  # noqa: BLE001 - any failure is exit code 2, never 1
        if args.json:
            print(json.dumps({"ok": False, "out": args.out, "error": _reason(why)}, indent=2))
        else:
            print(f"{args.source}: error: {_reason(why)}", file=sys.stderr)
        return ERROR
    if args.json:
        print(json.dumps({"out": args.out, "pivot": info.name, "sheet": info.sheet,
                          "location": info.location, "rows": len(table), "replaced": replaced,
                          **_check_json(report, report.ok)}, indent=2))  # fmt: skip
    else:
        if replaced:
            print(f"Replaced {args.out}.")
        print(
            f"Wrote {args.out}: {len(table):,} rows, "
            f"pivot {info.name!r} at {info.sheet}!{info.location}."
        )
        print(report)
    return OK if report.ok else NOT_OK


def _run_check(args: argparse.Namespace) -> int:
    code = OK
    results: list[dict[str, Any]] = []
    for path in args.files:
        try:
            report = check(path)
        except Exception as why:  # noqa: BLE001 - any failure is exit code 2, never 1
            code = ERROR
            results.append({"path": path, "ok": False, "error": _reason(why), "pivots": []})
            if not args.json:
                print(f"{path}: error: {_reason(why)}", file=sys.stderr)
            continue
        passed = report.ok and not (args.strict and report.warnings)
        if not passed and code == OK:
            code = NOT_OK
        results.append(_check_json(report, passed))
        if not args.json:
            print(report)
    if args.json:
        print(json.dumps({"ok": code == OK, "files": results}, indent=2))
    return code


def _run_refresh(args: argparse.Namespace) -> int:
    try:
        report = refresh(args.file, args.out, extend_source=not args.no_extend)
    except Exception as why:  # noqa: BLE001 - any failure is exit code 2, never 1
        if args.json:
            print(json.dumps({"ok": False, "path": args.file, "error": _reason(why)}, indent=2))
        else:
            print(f"{args.file}: error: {_reason(why)}", file=sys.stderr)
        return ERROR
    if args.json:
        print(json.dumps(_refresh_json(report), indent=2))
    else:
        print(report)
    return OK if report.ok else NOT_OK


def _reason(why: BaseException) -> str:
    """A short message, without a traceback, for an error the user can act on."""
    if isinstance(why, zipfile.BadZipFile):
        return "the file is not an Excel workbook (.xlsx)"
    if isinstance(why, PivotError):
        return str(why)
    if isinstance(why, FileNotFoundError):
        return f"file not found: {why.filename}"
    if isinstance(why, OSError):
        return why.strerror or str(why)
    if isinstance(why, KeyError):
        return f"the file is not a normal Excel workbook (missing {why})"
    return f"unexpected {type(why).__name__}: {why}"


def _check_json(report: CheckReport, passed: bool) -> dict[str, Any]:
    return {
        "path": report.path,
        "ok": passed,
        "error": None,
        "warnings": report.warnings,
        "pivots": [
            {
                "name": p.name,
                "sheet": p.sheet,
                "location": p.location,
                "source": p.source,
                "status": p.status,
                "differences": p.differences,
                "notes": p.notes,
            }
            for p in report.pivots
        ],
    }


def _refresh_json(report: RefreshReport) -> dict[str, Any]:
    return {
        "path": report.path,
        "out": report.out,
        "ok": report.ok,
        "error": None,
        "pivots": [
            {
                "name": p.name,
                "sheet": p.sheet,
                "before": p.before,
                "after": p.after,
                "status": p.status,
                "notes": p.notes,
            }
            for p in report.pivots
        ],
    }
