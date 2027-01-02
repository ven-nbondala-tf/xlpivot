"""Open files in Excel for Mac and report any that Excel will not open cleanly.

Usage: python tools/mac_open_check.py FILE_OR_FOLDER [...]

Each .xlsx is opened with ``open -a "Microsoft Excel"`` and Excel is asked for its workbooks.
A file that opens is closed again by name, and nothing else is touched. Excel shows a prompt
("We found a problem with some content") before it opens a damaged file, and the prompt keeps
the file out of Excel's workbook list, so a file that does not appear within the wait is
reported as BLOCKED: Excel is asking to repair it or cannot open it. The script then stops,
because the prompt has to be answered by a person, and the files after it are not opened.
Only files under ``_local`` should be passed, never a workbook somebody else has open.
"""

from __future__ import annotations

import subprocess
import sys
import time
from pathlib import Path

WAIT = 40  # seconds to wait for one file


def excel(script: str, *args: str) -> str:
    """Run one line of AppleScript in Excel. Names reach it as arguments, never as script text."""
    done = subprocess.run(
        [
            "osascript",
            "-e",
            "on run argv",
            "-e",
            f'tell application "Microsoft Excel" to {script}',
            "-e",
            "end run",
            *args,
        ],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    return done.stdout.strip() or done.stderr.strip()


def open_one(path: Path) -> str:
    subprocess.run(["open", "-a", "Microsoft Excel", str(path)], check=True)
    deadline = time.time() + WAIT
    while time.time() < deadline:
        names = excel("return name of every workbook")
        if path.name in names:
            title = excel("return name of workbook (item 1 of argv)", path.name)
            excel("close workbook (item 1 of argv) saving no", path.name)
            return "OPENED" if "Repaired" not in title else "REPAIRED"
        time.sleep(1)
    return "BLOCKED"


def main(args: list[str]) -> int:
    files: list[Path] = []
    for arg in args:
        p = Path(arg).resolve()
        files += sorted(p.glob("*.xlsx")) if p.is_dir() else [p]
    counts: dict[str, int] = {}
    for path in files:
        status = open_one(path)
        counts[status] = counts.get(status, 0) + 1
        if status != "OPENED":
            print(f"{status}: {path.name}")
        if status == "BLOCKED":
            print("Excel is waiting on a prompt. Answer it, then run the check again.")
            break
    print("Excel for Mac:", ", ".join(f"{k} {v}" for k, v in sorted(counts.items())))
    return 0 if set(counts) <= {"OPENED"} else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
