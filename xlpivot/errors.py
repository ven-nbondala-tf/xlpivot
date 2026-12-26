"""Errors raised by xlpivot. Messages use plain English and name the thing that is wrong."""

from __future__ import annotations


class PivotError(Exception):
    """Base class for every error xlpivot raises on purpose."""


class PivotValidationError(PivotError, ValueError):
    """The pivot request is wrong: a missing field, a clash, or a bad value."""


class PivotFileError(PivotError):
    """A file given to ``check`` or ``refresh`` cannot be read as an Excel workbook."""


class UnsupportedPivotFeature(PivotError):
    """The request uses something this version of xlpivot does not write.

    xlpivot never writes a pivot it is not sure is correct. It raises this error
    and names the feature instead.
    """

    def __init__(
        self, feature: str, hint: str = "", permanent: bool = False, message: str | None = None
    ) -> None:
        self.feature = feature
        # "yet" only for things on the roadmap. Permanent refusals are plain statements.
        custom = message
        message = (
            f"xlpivot does not support {feature}."
            if permanent
            else (f"xlpivot does not support {feature} yet.")
        )
        if hint:
            message = f"{message} {hint}"
        super().__init__(message if custom is None else custom)


class RefreshRefused(UnsupportedPivotFeature):
    """``refresh`` will not rewrite this file, because openpyxl would lose something in it.

    The message is a complete sentence. Nothing was changed.
    """

    def __init__(self, message: str) -> None:
        PivotError.__init__(self, message)
        self.feature = message
