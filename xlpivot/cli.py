"""The ``xlpivot`` command: check and refresh the pivots of Excel files from a shell or a CI job.

Exit codes: 0 when every pivot is current (check) or refreshed (refresh), 1 when any pivot is
stale, not checked or not refreshed, 2 when a file could not be read or an option is wrong.
"""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from collections.abc import Sequence
from typing import Any

from xlpivot import __version__
from xlpivot.check import CheckReport, check
from xlpivot.errors import PivotError
from xlpivot.refresh import RefreshReport, refresh

OK, NOT_OK, ERROR = 0, 1, 2


def main(argv: Sequence[str] | None = None) -> int:
    """Run the command and return the exit code."""
    parser = _parser()
    args = parser.parse_args(argv)
    if args.command == "check":
        return _run_check(args)
    return _run_refresh(args)


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlpivot",
        description="Check and refresh the pivot tables of Excel files, without Excel.",
        epilog="Exit codes: 0 all pivots current or refreshed, 1 a pivot is stale, not checked "
        "or not refreshed, 2 an error.",
    )
    parser.add_argument("--version", action="version", version=f"xlpivot {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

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
