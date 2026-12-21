"""``xlpivot.check``: list the pivots in a file and compare the stored values with the source."""

from __future__ import annotations

import os
from typing import Any


def check(path: str | os.PathLike[str]) -> Any:
    """Report each pivot's name, source and location, and whether its stored values are current."""
    raise NotImplementedError("check() is not implemented yet. This is the project scaffold.")
