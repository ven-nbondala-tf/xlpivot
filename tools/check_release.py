"""Check a release before it is built: the tag, the version and the CHANGELOG agree.

Usage: python tools/check_release.py vX.Y.Z

The CHANGELOG heading for the version carries the date of the tag (the tagger's date for an
annotated tag, the commit date for a lightweight one), so the date is never typed by hand.
"""

from __future__ import annotations

import pathlib
import re
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent


def problems(tag: str, version: str, changelog: str, tag_date: str) -> list[str]:
    """What is wrong with the release, as sentences. Empty when the three agree."""
    out: list[str] = []
    if tag != f"v{version}":
        out.append(f"The tag is {tag}, but xlpivot.__version__ is {version}.")
    heading = re.search(rf"^## {re.escape(version)} - (\S+)\s*$", changelog, re.M)
    if heading is None:
        out.append(f"CHANGELOG.md has no heading '## {version} - <date>'.")
    elif heading.group(1) != tag_date:
        out.append(
            f"CHANGELOG.md dates {version} as {heading.group(1)}, but the tag {tag} is "
            f"dated {tag_date}. Change the heading to '## {version} - {tag_date}'."
        )
    return out


def tag_date(tag: str) -> str:
    """The date of the tag, as git prints it in the tagger's own time zone."""
    for fmt in ("%(taggerdate:short)", "%(committerdate:short)"):
        shown = subprocess.run(
            ["git", "for-each-ref", f"refs/tags/{tag}", f"--format={fmt}"],
            cwd=ROOT, capture_output=True, text=True, check=True,
        ).stdout.strip()  # fmt: skip
        if shown:
            return shown
    raise SystemExit(f"check_release: the tag {tag} was not found")


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__)
        return 2
    sys.path.insert(0, str(ROOT))
    import xlpivot

    found = problems(
        argv[1], xlpivot.__version__, (ROOT / "CHANGELOG.md").read_text(), tag_date(argv[1])
    )
    for line in found:
        print(f"check_release: {line}", file=sys.stderr)
    if not found:
        print(f"check_release: {argv[1]} matches the version and the CHANGELOG")
    return 1 if found else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
