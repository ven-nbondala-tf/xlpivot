"""Chosen filter values and hidden items.

``filter_values={"Entity": ["US", "UK"]}`` selects items of a filter (page) field and
``hide_items={"Account": [7400]}`` hides items of a row or column field. Both keep the records
whose value is shown, so every total, percent and item list is worked out from those records, as
Excel does. The pivot cache still holds every item, so the XML marks the hidden ones (``h="1"``)
and the selected one (``item=`` on the page field).
"""

from __future__ import annotations

import datetime as dt
import decimal
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any

from xlpivot.errors import PivotValidationError

if TYPE_CHECKING:
    from xlpivot.model import PivotSpec
    from xlpivot.source import Source

Pairs = tuple[tuple[str, tuple[Any, ...]], ...]


def distinct(column: Sequence[Any]) -> list[Any]:
    """Distinct values in order of first appearance, which is the order of the cache items."""
    return list(dict.fromkeys(column))


def item_text(value: Any) -> str:
    """An item as a person reads it, for messages and for matching text from a file or CLI."""
    if value is None:
        return "(blank)"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, decimal.Decimal):
        return item_text(float(value))
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    return str(value)


def _same(item: Any, given: Any) -> bool:
    if item is None or given is None:
        if item is None and isinstance(given, str):
            return given.strip().casefold() == "(blank)"  # the text item_text shows for a blank
        return item is None and given is None
    if isinstance(item, bool) or isinstance(given, bool):
        if isinstance(item, bool) and isinstance(given, str):  # "TRUE" and "false" from text
            return item_text(item).casefold() == given.strip().casefold()
        return isinstance(item, bool) and isinstance(given, bool) and item == given
    if isinstance(item, str) and isinstance(given, str):
        return item.casefold() == given.casefold()
    if (
        isinstance(item, dt.datetime)
        and isinstance(given, dt.date)
        and not isinstance(given, dt.datetime)
    ):
        return item == dt.datetime(given.year, given.month, given.day)
    if isinstance(item, int | float | decimal.Decimal) and isinstance(
        given, int | float | decimal.Decimal
    ):
        return float(item) == float(given)
    if item == given:
        return True
    # Text from a file, the command line or an assistant names a number or a date by its digits.
    return isinstance(given, str) and item_text(item).casefold() == given.strip().casefold()


def find_item(field_name: str, items: Sequence[Any], given: Any) -> Any:
    """The item of ``items`` that ``given`` names, or an error that lists the items found."""
    for item in items:
        if _same(item, given):
            return item
    found = ", ".join(item_text(i) for i in sorted(items, key=_order))
    shown = item_text(given) if not isinstance(given, str) else given
    raise PivotValidationError(f"{field_name} has no item {shown!r}. Items found: {found}.")


def _order(value: Any) -> tuple[int, Any]:
    if value is None:
        return (2, 0)
    if isinstance(value, str):
        return (1, value.casefold())
    return (0, value if not isinstance(value, bool) else int(value))


def clean_mapping(label: str, mapping: Mapping[str, Any] | None) -> Pairs:
    """Check the shape of ``filter_values`` or ``hide_items`` and return it as pairs."""
    if mapping is None:
        return ()
    if not isinstance(mapping, Mapping):
        raise PivotValidationError(
            f"{label} must be a mapping of field to items, for example "
            f'{{"Entity": ["US", "UK"]}}. Found {mapping!r}.'
        )
    out: list[tuple[str, tuple[Any, ...]]] = []
    for name, chosen in mapping.items():
        if not isinstance(name, str):
            raise PivotValidationError(f"{label} needs field names as keys. Found {name!r}.")
        many = list(chosen) if isinstance(chosen, list | tuple | set | frozenset) else [chosen]
        if not many:
            raise PivotValidationError(f"{label} for {name!r} is empty. Name at least one item.")
        out.append((name, tuple(many)))
    return tuple(out)


@dataclass
class Selection:
    """What a spec's choices mean for one source."""

    hidden: dict[str, list[int]] = field(default_factory=dict)  # row/column field -> cache items
    picked: dict[str, list[int]] = field(default_factory=dict)  # filter field -> cache items
    keep: list[int] | None = None  # the records that are shown, or None for all of them

    def single(self, name: str) -> int | None:
        """The one selected cache item of a filter field, when exactly one is selected."""
        chosen = self.picked.get(name)
        return chosen[0] if chosen is not None and len(chosen) == 1 else None


def resolve(spec: PivotSpec, source: Source) -> Selection:
    """Match the spec's values to the source's items, and find the records that stay."""
    result = Selection()
    if not spec.selected and not spec.hidden:
        return result
    tests: list[tuple[list[Any], set[int]]] = []
    for pairs, picking in ((spec.selected, True), (spec.hidden, False)):
        for name, given in pairs:
            column = source.columns[source.index(name)]
            items = distinct(column)
            at = {id(v): j for j, v in enumerate(items)}
            chosen: list[int] = []
            for g in given:
                j = at[id(find_item(name, items, g))]
                if j not in chosen:
                    chosen.append(j)
            if picking:
                if len(chosen) < len(items):
                    result.picked[name] = sorted(chosen)
                    tests.append((column, {items[j] for j in chosen}))
            else:
                if len(chosen) >= len(items):
                    raise PivotValidationError(
                        f"hide_items would hide every item of {name!r}. Leave at least one."
                    )
                result.hidden[name] = sorted(chosen)
                hidden_values = {items[j] for j in chosen}
                tests.append((column, {v for v in items if v not in hidden_values}))
    if tests:
        result.keep = [
            i for i in range(source.n_records) if all(col[i] in allowed for col, allowed in tests)
        ]
        if not result.keep:
            raise PivotValidationError(
                "The chosen filter values and hidden items leave no records, so the pivot "
                "would be empty. Choose other values."
            )
    return result


def reconcile(spec: PivotSpec, source: Source) -> tuple[Pairs, Pairs, list[str]]:
    """The spec's choices after the data changed, and a note for each one that is gone.

    A chosen or hidden value that is no longer in the data is dropped, as Excel does when it
    refreshes. When nothing of a choice is left, the field goes back to showing every item.
    """
    notes: list[str] = []
    out: list[list[tuple[str, tuple[Any, ...]]]] = [[], []]
    for target, pairs, verb in ((0, spec.selected, "chosen"), (1, spec.hidden, "hidden")):
        for name, given in pairs:
            items = distinct(source.columns[source.index(name)])
            kept: list[Any] = []
            for g in given:
                try:
                    find_item(name, items, g)
                except PivotValidationError:
                    notes.append(
                        f"{name}: {item_text(g)!r} is no longer in the data, so it is not {verb}."
                    )
                else:
                    kept.append(g)
            if kept and (target == 0 or len(kept) < len(items)):
                out[target].append((name, tuple(kept)))
            elif given and not kept:
                notes.append(f"{name}: none of the {verb} items is left, so all items are shown.")
    return tuple(out[0]), tuple(out[1]), notes
