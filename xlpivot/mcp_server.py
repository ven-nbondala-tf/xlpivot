"""``xlpivot-mcp``: an MCP server (stdio) that lets an AI assistant build and check pivot tables.

Three tools: ``describe_source``, ``build_pivot`` and ``check``. The server works only inside the
folder given with ``--root``. It refuses any path that leaves that folder (symbolic links
included), never deletes anything, and never overwrites a file unless ``overwrite`` is true.

Needs the ``xlpivot[mcp]`` extra. Nothing is ever printed to standard output except protocol
messages, because standard output is the channel to the assistant.
"""

from __future__ import annotations

import argparse
import datetime as dt
import decimal
import functools
import importlib
import os
import sys
import zipfile
from collections.abc import Callable, Sequence
from typing import Any

from xlpivot import __version__
from xlpivot.check import check as check_file
from xlpivot.cli import _build_options, _check_json, _parser, _reason
from xlpivot.errors import PivotError, PivotValidationError
from xlpivot.frame import write_pivot_workbook
from xlpivot.sources import read_file

SAMPLE_ROWS = 5
SOURCE_SUFFIXES = (".csv", ".parquet", ".xlsx")

INSTRUCTIONS = (
    "Build native Excel pivot tables (clickable in Excel, not pandas summaries). Call "
    "describe_source first to see the columns and types, then build_pivot, and read the 'status' "
    "it returns: 'current' means the numbers in the pivot match the data. Field names are case "
    "sensitive. Paths are relative to the folder the server was started in."
)


def _kind(value: Any) -> str:
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, int | float | decimal.Decimal):
        return "number"
    if isinstance(value, dt.date | dt.datetime):
        return "date"
    return "text"


def _json(value: Any) -> Any:
    if isinstance(value, dt.datetime | dt.date):
        return value.isoformat()
    if isinstance(value, decimal.Decimal):
        return str(value)
    return value


class Workspace:
    """The three tools, limited to one folder. Used by the server and by the tests."""

    def __init__(self, root: str | os.PathLike[str]) -> None:
        self.root = os.path.realpath(os.fspath(root))
        if not os.path.isdir(self.root):
            raise PivotValidationError(f"--root {self.root!r} is not a folder.")

    def _path(self, path: str, what: str) -> str:
        """The real path of ``path`` inside the root, or an error."""
        if not isinstance(path, str) or not path or "\x00" in path:
            raise PivotValidationError(f"{what} must be a file path.")
        full = os.path.realpath(os.path.join(self.root, path))
        if os.path.commonpath([self.root, full]) != self.root:
            raise PivotValidationError(
                f"{what} {path!r} is outside the folder this server may use. Use a path inside it."
            )
        return full

    def _relative(self, full: str) -> str:
        return os.path.relpath(full, self.root)

    def describe_source(self, path: str, sheet: str | None = None) -> dict[str, Any]:
        """Columns, types, row count and the first five rows of a .csv, .parquet or .xlsx file."""
        full = self._path(path, "path")
        if not full.lower().endswith(SOURCE_SUFFIXES):
            raise PivotValidationError("path must be a .csv, .parquet or .xlsx file.")
        heads, table, _ = read_file(full, sheet=sheet)
        columns = []
        for j, name in enumerate(heads):
            kinds = {_kind(row[j]) for row in table if row[j] is not None and row[j] != ""}
            kind = "empty" if not kinds else kinds.pop() if len(kinds) == 1 else "mixed"
            columns.append({"name": name, "type": kind})
        return {
            "path": self._relative(full),
            "rows": len(table),
            "columns": columns,
            "sample": [[_json(v) for v in row] for row in table[:SAMPLE_ROWS]],
            "note": "CSV dates are text. Pass parse_dates to build_pivot to use them as dates.",
        }

    def build_pivot(
        self,
        path: str,
        out: str,
        rows: list[str],
        values: list[str],
        columns: list[str] | None = None,
        filters: list[str] | None = None,
        layout: str = "compact",
        sort: str | None = None,
        sort_by_value: str | None = None,
        group_dates: str | None = None,
        show_as: str | None = None,
        parse_dates: list[str] | None = None,
        sheet: str | None = None,
        overwrite: bool = False,
    ) -> dict[str, Any]:
        """Write a workbook with the data and one native pivot table, then check it."""
        source = self._path(path, "path")
        target = self._path(out, "out")
        if not target.lower().endswith(".xlsx"):
            raise PivotValidationError("out must be a file name ending in .xlsx.")
        if target == source:
            raise PivotValidationError("out must be a different file from path.")
        if os.path.exists(target) and not overwrite:
            raise PivotValidationError(
                f"{out!r} already exists. Choose another name, or pass overwrite=true to replace "
                "it."
            )
        if not os.path.isdir(os.path.dirname(target)):
            raise PivotValidationError(f"The folder of {out!r} does not exist.")
        args = _parser().parse_args(["build", "x", "-o", "y"])
        args.rows = ",".join(rows)
        args.columns = ",".join(columns or [])
        args.filters = ",".join(filters or [])
        args.value = list(values)
        args.layout = layout
        args.sort = sort
        args.sort_by_value = sort_by_value
        args.group_dates = group_dates
        args.show_as = show_as
        args.parse_dates = ",".join(parse_dates or [])
        heads, table, date_only = read_file(source, sheet=sheet, parse_dates=parse_dates or [])
        info = write_pivot_workbook(heads, table, date_only, target, **_build_options(args))
        report = check_file(target)
        checked = _check_json(report, report.ok)
        checked["path"] = self._relative(target)
        return {
            "out": self._relative(target),
            "rows": len(table),
            "pivot": info.name,
            "sheet": info.sheet,
            "location": info.location,
            "status": "current" if report.ok else "not current",
            **checked,
        }

    def check(self, path: str) -> dict[str, Any]:
        """Compare each pivot's stored numbers in an .xlsx file with its source data."""
        full = self._path(path, "path")
        if not full.lower().endswith(".xlsx"):
            raise PivotValidationError("path must be an .xlsx file.")
        report = check_file(full)
        checked = _check_json(report, report.ok)
        checked["path"] = self._relative(full)
        return checked


def create_server(root: str | os.PathLike[str]) -> Any:
    """An MCP server with the three tools, limited to ``root``."""
    server_class: Any = None
    tool_error: Any = None
    for module, name in (("mcp.server.mcpserver", "MCPServer"), ("mcp.server.fastmcp", "FastMCP")):
        try:
            server_class = getattr(importlib.import_module(module), name)
            tool_error = importlib.import_module(f"{module}.exceptions").ToolError
            break
        except (ImportError, AttributeError):
            continue
    if server_class is None:
        raise PivotValidationError("xlpivot-mcp needs the MCP package: pip install 'xlpivot[mcp]'")
    space = Workspace(root)
    server = server_class("xlpivot", instructions=INSTRUCTIONS)
    for name, function in (
        ("describe_source", space.describe_source),
        ("build_pivot", space.build_pivot),
        ("check", space.check),
    ):
        server.tool(name=name)(_explained(function, tool_error, space.root))
    return server


def _explained(function: Callable[..., Any], tool_error: Any, root: str) -> Callable[..., Any]:
    """Report an xlpivot error to the assistant with its message, so it can correct the call.

    The MCP package shows only "Error executing tool" for an ordinary exception. The folder the
    server runs in is removed from the message, so the assistant sees relative paths only.
    """

    @functools.wraps(function)
    def tool(*args: Any, **kwargs: Any) -> Any:
        try:
            return function(*args, **kwargs)
        except (PivotError, OSError, zipfile.BadZipFile) as why:
            raise tool_error(_reason(why).replace(root + os.sep, "").replace(root, ".")) from None

    return tool


def main(argv: Sequence[str] | None = None) -> int:
    """Run the server on standard input and output."""
    parser = argparse.ArgumentParser(
        prog="xlpivot-mcp",
        description="MCP server (stdio) that builds and checks native Excel pivot tables. "
        "It reads and writes only inside --root.",
    )
    parser.add_argument("--version", action="version", version=f"xlpivot-mcp {__version__}")
    parser.add_argument(
        "--root", required=True, metavar="FOLDER", help="the only folder it may use"
    )
    args = parser.parse_args(argv)
    try:
        server = create_server(args.root)
    except PivotValidationError as why:
        print(f"xlpivot-mcp: error: {why}", file=sys.stderr)
        return 2
    server.run(transport="stdio")
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
