"""The files written for AI assistants: the skill, llms.txt and the README section."""

import contextlib
import io
import pathlib
import re
import shlex

import pandas as pd
import pytest

import xlpivot
from xlpivot.cli import main

ROOT = pathlib.Path(__file__).resolve().parent.parent
SKILL = ROOT / "integrations" / "skill" / "xlpivot" / "SKILL.md"
LLMS = ROOT / "llms.txt"
pytestmark = pytest.mark.skipif(not SKILL.exists(), reason="integrations/ is not in the package")

CSV = "Region,Quarter,Revenue,Units\nEast,Q1,100,3\nWest,Q1,250,4\nEast,Q2,120,2\n"
BANNED = ("—", "–", "comprehensive", "seamless", "robust", "leverage")


def fenced(text, language):
    """The bodies of the fenced blocks with this language tag ("" for an untagged block)."""
    found, current, tag = [], None, ""
    for line in text.split("\n"):
        if line.startswith("```"):
            if current is None:
                current, tag = [], line[3:]
            else:
                if tag == language:
                    found.append("\n".join(current))
                current = None
        elif current is not None:
            current.append(line)
    return found


def test_the_skill_has_front_matter_and_no_banned_words():
    text = SKILL.read_text()
    head = text.split("---")[1]
    assert re.search(r"^name: xlpivot$", head, re.M)
    description = re.search(r"^description: (.+)$", head, re.M)
    assert description and "pivot table" in description.group(1)
    assert len(description.group(1)) < 400
    for word in BANNED:
        assert word not in text.lower(), word


def test_the_skills_commands_and_python_run(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "sales.csv").write_text(CSV)
    text = SKILL.read_text()
    for block in fenced(text, "python"):
        exec(compile(block, "SKILL.md", "exec"), {"pd": pd, "xlpivot": xlpivot})
    assert xlpivot.check("report.xlsx").ok
    commands = [
        line
        for block in fenced(text, "")
        for line in block.splitlines()
        if line.startswith("xlpivot build sales.csv") or line.startswith("xlpivot check")
    ]
    assert len(commands) == 2
    for line in commands:
        with contextlib.redirect_stdout(io.StringIO()):
            assert main(shlex.split(line)[1:]) == 0, line


def test_llms_txt_links_and_commands():
    text = LLMS.read_text()
    assert text.startswith("# xlpivot\n\n> ")
    for path in re.findall(r"blob/main/([^)\s]+)\)", text) + re.findall(
        r"tree/main/([^)\s]+)\)", text
    ):
        assert (ROOT / path).exists(), path
    for word in BANNED:
        assert word not in text.lower(), word


def test_the_readme_has_the_ai_section_and_mcp_config():
    readme = (ROOT / "README.md").read_text()
    assert "## For AI assistants" in readme
    assert "claude mcp add xlpivot -- xlpivot-mcp --root" in readme
    import json

    config = json.loads(fenced(readme, "json")[0])
    assert config["mcpServers"]["xlpivot"]["command"] == "xlpivot-mcp"
