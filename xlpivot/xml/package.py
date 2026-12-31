"""Wiring: part objects that openpyxl's writer accepts, plus relationships and content types.

openpyxl's writer treats each item in ``worksheet._pivots`` through a small set of attributes:
``cache``, ``cacheId``, ``path``, ``rel_type``, ``_id`` and ``_write``. The classes here supply
those, so a plain ``workbook.save()`` writes xlpivot's own XML and none of openpyxl's pivot
classes are used for writing.
"""

from __future__ import annotations

from types import SimpleNamespace
from typing import Any

from xlpivot.compute import Layout
from xlpivot.model import PivotSpec
from xlpivot.source import Source
from xlpivot.xml.cache import definition_xml, records_xml
from xlpivot.xml.table import table_xml

_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_CT_BASE = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def _rels(rel_type: str, target: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<Relationships xmlns="{_REL_NS}">'
        f'<Relationship Id="rId1" Type="{_REL_BASE}/{rel_type}" Target="{target}"/>'
        "</Relationships>"
    ).encode()


class RecordsPart:
    mime_type = _CT_BASE + "pivotCacheRecords+xml"

    def __init__(self, cache: CachePart) -> None:
        self.cache = cache

    @property
    def path(self) -> str:
        return f"/xl/pivotCache/pivotCacheRecords{self.cache._id}.xml"


class CachePart:
    """One pivot cache. Pivots on the same source share one."""

    rel_type = f"{_REL_BASE}/pivotCacheDefinition"
    mime_type = _CT_BASE + "pivotCacheDefinition+xml"

    def __init__(self, source: Source, cache_id: int, refresh_on_open: bool) -> None:
        self.source = source
        self.cacheId = cache_id
        self.refresh_on_open = refresh_on_open
        self.axis_fields: dict[str, None] = {}
        self._id = 1

    @property
    def path(self) -> str:
        return f"/xl/pivotCache/pivotCacheDefinition{self._id}.xml"

    def _write(self, archive: Any, manifest: Any) -> None:
        records = RecordsPart(self)
        archive.writestr(
            f"xl/pivotCache/_rels/pivotCacheDefinition{self._id}.xml.rels",
            _rels("pivotCacheRecords", f"pivotCacheRecords{self._id}.xml"),
        )
        archive.writestr(
            self.path[1:], definition_xml(self.source, self.axis_fields, self.refresh_on_open)
        )
        manifest.append(self)
        archive.writestr(records.path[1:], records_xml(self.source, self.axis_fields))
        manifest.append(records)


class TablePart:
    """One pivot table, as openpyxl's writer sees it."""

    rel_type = f"{_REL_BASE}/pivotTable"
    mime_type = _CT_BASE + "pivotTable+xml"

    def __init__(
        self,
        spec: PivotSpec,
        layout: Layout,
        cache: CachePart,
        location_ref: str,
        box: tuple[int, int, int, int],
        format_ids: tuple[int | None, ...] = (),
        autofit: bool = True,
    ) -> None:
        self.format_ids = format_ids
        self.autofit = autofit
        self.spec = spec
        self.layout = layout
        self.cache = cache
        self.name = spec.name
        self.location = SimpleNamespace(ref=location_ref)
        self.box = box  # first row, first column, last row, last column, filter cells included
        self._id = 1

    @property
    def cacheId(self) -> int:
        return self.cache.cacheId

    @property
    def path(self) -> str:
        return f"/xl/pivotTables/pivotTable{self._id}.xml"

    def _write(self, archive: Any, manifest: Any) -> None:
        archive.writestr(
            f"xl/pivotTables/_rels/pivotTable{self._id}.xml.rels",
            _rels(
                "pivotCacheDefinition", f"../pivotCache/pivotCacheDefinition{self.cache._id}.xml"
            ),
        )
        xml = table_xml(
            self.spec,
            self.cache.source,
            self.layout,
            self.cacheId,
            self.location.ref,
            self.format_ids,
            self.autofit,
        )
        archive.writestr(self.path[1:], xml)
        manifest.append(self)
        if self.cache.path[1:] not in archive.namelist():
            self.cache._write(archive, manifest)
