"""Check a release before it is built: the tag, the version and the CHANGELOG agree.

Usage: python tools/check_release.py vX.Y.Z [--notes RELEASE_NOTES.md]

With ``--notes`` the release notes must also report the Excel for Mac open check
(``Excel for Mac: OPENED <n>``, printed by tools/mac_open_check.py) and the Windows check, so a
release cannot go out with the Excel numbers left out.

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


def notes_problems(notes: str) -> list[str]:
    """What the release notes leave out of the Excel checks."""
    out: list[str] = []
    mac = re.search(r"Excel for Mac: OPENED (\d+)\s*$", notes, re.M)
    if mac is None:
        out.append(
            "The notes have no line 'Excel for Mac: OPENED <n>' from tools/mac_open_check.py."
        )
    elif re.search(r"Excel for Mac:.*(REPAIRED|BLOCKED)", notes):
        out.append("The Excel for Mac check reports files that were repaired or blocked.")
    if not re.search(r"Windows.*\b\d+ files?\b.*SAME|SAME.*Windows", notes, re.S):
        out.append("The notes do not report the Excel for Windows check (files and SAME).")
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
    notes = None
    if len(argv) == 4 and argv[2] == "--notes":
        notes = pathlib.Path(argv[3]).read_text()
        argv = argv[:2]
    if len(argv) != 2:
        print(__doc__)
        return 2
    sys.path.insert(0, str(ROOT))
    import xlpivot

    found = problems(
        argv[1], xlpivot.__version__, (ROOT / "CHANGELOG.md").read_text(), tag_date(argv[1])
    )
    if notes is not None:
        found += notes_problems(notes)
    for line in found:
        print(f"check_release: {line}", file=sys.stderr)
    if not found:
        print(f"check_release: {argv[1]} matches the version and the CHANGELOG")
    return 1 if found else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
