"""The MCP server: the folder limit, the three tools, and a real stdio session."""

import asyncio
import datetime as dt
import json
import os
import sys

import pytest

import xlpivot
from xlpivot.errors import PivotValidationError
from xlpivot.mcp_server import Workspace, main

CSV = (
    "Region,Quarter,Date,Revenue,Units\n"
    "East,Q1,2026-01-05,100,3\nWest,Q1,2026-02-10,250.5,4\n"
    "East,Q2,2026-04-01,120,2\nNorth,Q2,2026-05-20,90,5\nWest,Q2,2026-07-02,80,1\n"
    "East,Q3,2026-08-01,70,1\nWest,Q3,2026-09-01,60,2\n"
)


@pytest.fixture
def root(tmp_path):
    (tmp_path / "sales.csv").write_text(CSV)
    return tmp_path


def test_describe_source(root):
    out = Workspace(root).describe_source("sales.csv")
    assert out["rows"] == 7 and len(out["sample"]) == 5
    types = {c["name"]: c["type"] for c in out["columns"]}
    assert types == {
        "Region": "text",
        "Quarter": "text",
        "Date": "text",
        "Revenue": "number",
        "Units": "number",
    }
    json.dumps(out)


def test_describe_source_types_dates_decimals_and_blanks(root):
    pytest.importorskip("pyarrow")
    import decimal

    import pyarrow as pa
    import pyarrow.parquet as pq

    pq.write_table(
        pa.table(
            {
                "D": pa.array([dt.date(2026, 1, 1), None]),
                "M": pa.array([decimal.Decimal("1.50"), decimal.Decimal("2")], pa.decimal128(8, 2)),
                "E": pa.array([None, None], pa.string()),
            }
        ),
        root / "t.parquet",
    )
    out = Workspace(root).describe_source("t.parquet")
    assert {c["name"]: c["type"] for c in out["columns"]} == {
        "D": "date",
        "M": "number",
        "E": "empty",
    }
    assert out["sample"][0] == ["2026-01-01", "1.50", None]
    json.dumps(out)


def test_build_pivot_writes_a_checked_workbook(root):
    space = Workspace(root)
    out = space.build_pivot(
        "sales.csv",
        "report.xlsx",
        rows=["Region"],
        columns=["Quarter"],
        values=["Revenue:sum:currency", "Units:count"],
        sort="Region:desc",
    )
    assert out["status"] == "current" and out["out"] == "report.xlsx"
    assert out["path"] == "report.xlsx" and str(root) not in json.dumps(out)
    assert out["rows"] == 7 and out["pivot"] == "Pivot" and out["sheet"] == "Summary"
    assert xlpivot.check(root / "report.xlsx").ok
    checked = space.check("report.xlsx")
    assert checked["ok"] is True and checked["path"] == "report.xlsx"
    assert str(root) not in json.dumps(checked)


def test_build_pivot_options(root):
    out = Workspace(root).build_pivot(
        "sales.csv",
        "d.xlsx",
        rows=["Date"],
        values=["Revenue:sum"],
        parse_dates=["Date"],
        group_dates="Date:years,months",
    )
    assert out["status"] == "current"
    shared = Workspace(root).build_pivot(
        "sales.csv",
        "s.xlsx",
        rows=["Region"],
        values=["Revenue:sum"],
        show_as="Revenue:percent_of_total",
    )
    assert shared["status"] == "current"


def test_never_overwrites_without_the_flag(root):
    space = Workspace(root)
    space.build_pivot("sales.csv", "r.xlsx", rows=["Region"], values=["Revenue:sum"])
    before = (root / "r.xlsx").read_bytes()
    with pytest.raises(PivotValidationError, match="already exists"):
        space.build_pivot("sales.csv", "r.xlsx", rows=["Quarter"], values=["Units:sum"])
    assert (root / "r.xlsx").read_bytes() == before
    space.build_pivot("sales.csv", "r.xlsx", rows=["Quarter"], values=["Units:sum"], overwrite=True)
    assert (root / "r.xlsx").read_bytes() != before


def test_refuses_paths_outside_the_root(root, tmp_path_factory):
    other = tmp_path_factory.mktemp("other")
    (other / "secret.csv").write_text(CSV)
    space = Workspace(root)
    for bad in ("../x.csv", str(other / "secret.csv"), "/etc/passwd", "sub/../../x.csv"):
        with pytest.raises(PivotValidationError, match="outside the folder"):
            space.describe_source(bad)
    link = root / "link.csv"
    link.symlink_to(other / "secret.csv")
    with pytest.raises(PivotValidationError, match="outside the folder"):
        space.describe_source("link.csv")
    with pytest.raises(PivotValidationError, match="outside the folder"):
        space.build_pivot("sales.csv", "../out.xlsx", rows=["Region"], values=["Revenue:sum"])
    with pytest.raises(PivotValidationError, match="outside the folder"):
        space.check("../x.xlsx")
    assert not (other / "out.xlsx").exists()


def test_other_refusals(root):
    space = Workspace(root)
    with pytest.raises(PivotValidationError, match="ending in .xlsx"):
        space.build_pivot("sales.csv", "r.txt", rows=["Region"], values=["Revenue:sum"])
    space.build_pivot("sales.csv", "same.xlsx", rows=["Region"], values=["Revenue:sum"])
    with pytest.raises(PivotValidationError, match="different file"):
        space.build_pivot("same.xlsx", "same.xlsx", rows=["Region"], values=["Revenue:sum"])
    with pytest.raises(PivotValidationError, match="does not exist"):
        space.build_pivot("sales.csv", "nope/r.xlsx", rows=["Region"], values=["Revenue:sum"])
    with pytest.raises(PivotValidationError, match="no field 'Nope'"):
        space.build_pivot("sales.csv", "r.xlsx", rows=["Nope"], values=["Revenue:sum"])
    assert not (root / "r.xlsx").exists()
    with pytest.raises(PivotValidationError, match=r"\.csv, \.parquet or \.xlsx"):
        (root / "a.txt").write_text("x")
        space.describe_source("a.txt")
    with pytest.raises(PivotValidationError, match="is not a folder"):
        Workspace(root / "missing")


def test_main_needs_a_real_root(tmp_path, capsys):
    assert main(["--root", str(tmp_path / "missing")]) == 2
    assert "is not a folder" in capsys.readouterr().err


def test_a_real_stdio_session(root):
    pytest.importorskip("mcp")
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    async def session() -> dict[str, object]:
        params = StdioServerParameters(
            command=sys.executable,
            args=["-m", "xlpivot.mcp_server", "--root", str(root)],
            env={**os.environ, "PYTHONPATH": os.pathsep.join(sys.path)},
        )
        async with (
            stdio_client(params, errlog=sys.__stderr__) as (read, write),
            ClientSession(read, write) as client,
        ):
            await client.initialize()
            tools = {t.name for t in (await client.list_tools()).tools}
            described = await client.call_tool("describe_source", {"path": "sales.csv"})
            built = await client.call_tool(
                "build_pivot",
                {
                    "path": "sales.csv",
                    "out": "r.xlsx",
                    "rows": ["Region"],
                    "values": ["Revenue:sum"],
                },
            )
            outside = await client.call_tool("describe_source", {"path": "../x.csv"})
            missing = await client.call_tool("describe_source", {"path": "nope.csv"})
            return {
                "tools": tools,
                "described": described,
                "built": built,
                "outside": outside,
                "missing": missing,
            }

    def failed(r):  # the field is isError in mcp 1.x and is_error in mcp 2.x
        return bool(getattr(r, "is_error", getattr(r, "isError", False)))

    result = asyncio.run(asyncio.wait_for(session(), 60))
    assert result["tools"] == {"describe_source", "build_pivot", "check"}
    assert not failed(result["described"]) and "Revenue" in str(result["described"].content)
    assert not failed(result["built"]) and '"current"' in str(result["built"].content)
    assert failed(result["outside"]) and "outside the folder" in str(result["outside"].content)
    assert xlpivot.check(root / "r.xlsx").ok


def test_describe_source_marks_text_columns_that_look_like_dates(root):
    out = Workspace(root).describe_source("sales.csv")
    kinds = {c["name"]: c for c in out["columns"]}
    assert kinds["Date"] == {"name": "Date", "type": "text", "looks_like": "date"}
    assert "looks_like" not in kinds["Region"] and "looks_like" not in kinds["Revenue"]
    assert "parse_dates" in out["note"]
    (root / "mixed.csv").write_text("D\n2026-01-05\nnot a date\n\n")
    assert "looks_like" not in Workspace(root).describe_source("mixed.csv")["columns"][0]
    (root / "stamps.csv").write_text("D\n2026-01-05 10:30:00\n2026-02-01T08:00\n")
    assert Workspace(root).describe_source("stamps.csv")["columns"][0]["looks_like"] == "date"


def test_a_looks_like_date_column_can_be_grouped_after_parse_dates(root):
    out = Workspace(root).build_pivot(
        "sales.csv",
        "g.xlsx",
        rows=["Date"],
        values=["Revenue:sum"],
        parse_dates=["Date"],
        group_dates="Date:years,months",
    )
    assert out["status"] == "current"


def test_values_as_a_dict_or_a_list(root):
    space = Workspace(root)
    for n, values in enumerate(
        [
            {"Revenue": "sum"},
            {"Revenue": ["sum", "currency"], "Units": "count"},
            ["Revenue:sum:currency", "Units:count"],
        ]
    ):
        out = space.build_pivot("sales.csv", f"v{n}.xlsx", rows=["Region"], values=values)
        assert out["status"] == "current"
    first = space.check("v0.xlsx")
    assert first["ok"] is True


@pytest.mark.parametrize(
    ("values", "message"),
    [
        ("Revenue:sum", "values must be a list"),
        ([5], "values must be a list"),
        ({"Revenue": []}, "must be a function"),
        ({"Revenue": ["sum", "currency", "extra"]}, "must be a function"),
        ({"Revenue": [5]}, "must be a function"),
    ],
)
def test_bad_values_say_what_to_pass(root, values, message):
    with pytest.raises(PivotValidationError, match=message):
        Workspace(root).build_pivot("sales.csv", "b.xlsx", rows=["Region"], values=values)
    assert not (root / "b.xlsx").exists()


def test_every_tool_parameter_has_a_description(root):
    pytest.importorskip("mcp")
    from xlpivot.mcp_server import create_server

    server = create_server(root)

    async def listing():
        return await server.list_tools()

    tools = asyncio.run(listing())
    tools = getattr(tools, "tools", tools)
    assert {t.name for t in tools} == {"describe_source", "build_pivot", "check"}
    for tool in tools:
        schema = getattr(tool, "inputSchema", None) or tool.input_schema
        assert schema["properties"], tool.name
        for name, prop in schema["properties"].items():
            assert prop.get("description"), f"{tool.name}.{name} has no description"
    build = next(t for t in tools if t.name == "build_pivot")
    schema = getattr(build, "inputSchema", None) or build.input_schema
    assert "Revenue:sum:currency" in schema["properties"]["values"]["description"]
    assert "'Region:desc'" in schema["properties"]["sort"]["description"]


def test_tool_errors_keep_their_message_and_hide_the_root(root):
    pytest.importorskip("mcp")
    from xlpivot.mcp_server import create_server

    server = create_server(root)

    async def call():
        return await server.call_tool("describe_source", {"path": "gone.csv"})

    with pytest.raises(Exception) as err:
        asyncio.run(call())
    assert "gone.csv" in str(err.value) and str(root) not in str(err.value)


def test_a_bad_zip_is_reported_not_crashed(root):
    (root / "bad.xlsx").write_text("not a zip")
    with pytest.raises(Exception, match="not an Excel workbook|not a normal"):
        Workspace(root).check("bad.xlsx")
    with pytest.raises(PivotValidationError, match="must be a file path"):
        Workspace(root).describe_source("")
    with pytest.raises(PivotValidationError, match="must be an .xlsx file"):
        Workspace(root).check("sales.csv")
