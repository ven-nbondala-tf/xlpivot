"""The patch helpers on files that are not the ones xlpivot writes: refusals and fallbacks."""

import io
import re
import zipfile

import pytest

import xlpivot
from tests.helpers import workbook
from xlpivot.errors import RefreshRefused
from xlpivot.patch import (
    PivotParts,
    _cell,
    carry_cache_extension,
    carry_chart_formats,
    carry_ids,
    format_codes,
    patch_sheet,
    renumber_formats,
    style_map,
)

CHART_FORMATS = (
    b'<chartFormats count="1"><chartFormat chart="0" format="0" series="1">'
    b'<pivotArea type="data" outline="0" fieldPosition="0"><references count="1">'
    b'<reference field="0" count="1" selected="0"><x v="0"/></reference></references>'
    b"</pivotArea></chartFormat></chartFormats>"
)


def real_parts():
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    buffer = io.BytesIO()
    wb.save(buffer)
    with zipfile.ZipFile(buffer) as z:
        return (
            z.read("xl/pivotTables/pivotTable1.xml"),
            z.read("xl/pivotCache/pivotCacheDefinition1.xml"),
        )


OLD = PivotParts("S", "xl/worksheets/sheet1.xml", "t", "c", "r", "7", "rId9")


def test_fallbacks_without_a_styles_part():
    assert format_codes(None) == {}
    assert style_map(None) == {"General": 0}


def test_a_number_format_the_file_does_not_have_is_refused():
    with pytest.raises(RefreshRefused, match="has no number format"):
        renumber_formats(b'<x numFmtId="170"/>', {170: "0.0%"}, {})


def test_a_table_without_a_cache_id_is_refused():
    with pytest.raises(RefreshRefused, match="no cache id"):
        carry_ids(b"<pivotTableDefinition name='x'></pivotTableDefinition>", b"<a/>", OLD)


def test_the_old_extensions_join_a_new_cache_that_has_other_extensions():
    new = b"<pivotCacheDefinition><extLst><ext uri='other'/></extLst></pivotCacheDefinition>"
    old = b"<pivotCacheDefinition><extLst><ext uri='mine'/></extLst></pivotCacheDefinition>"
    merged = carry_cache_extension(old, new)
    assert merged.count(b"<ext ") == 2 and b"mine" in merged and b"other" in merged


def test_chart_formats_are_dropped_when_they_no_longer_fit():
    table, cache = real_parts()
    old_table = table.replace(b"<pivotTableStyleInfo", CHART_FORMATS + b"<pivotTableStyleInfo", 1)
    kept = carry_chart_formats(old_table, table, cache, cache)
    assert kept is not None and b"<chartFormats" in kept
    renamed = re.sub(rb'(<cacheField name=")Region', rb"\1Area", cache, count=1)
    assert carry_chart_formats(old_table, table, cache, renamed) is None
    changed = cache.replace(b'v="East"', b'v="Eastern"', 1)
    assert carry_chart_formats(old_table, table, cache, changed) is None
    bare = re.sub(rb"<pivotTableStyleInfo[^>]*/>", b"", table)
    assert b"<chartFormats" in carry_chart_formats(old_table, bare, cache, cache)


def test_cells_of_other_kinds_are_written_or_skipped():
    assert 't="b"' in _cell("A1", True, "b", "General", {})
    assert _cell("A1", float("inf"), "n", "General", {}) is None


def test_a_sheet_part_that_is_not_a_worksheet_is_refused():
    with pytest.raises(RefreshRefused, match="no sheetData"):
        patch_sheet(b"<worksheet></worksheet>", [], {})
    with pytest.raises(RefreshRefused, match="row in a sheet part has no number"):
        patch_sheet(b"<worksheet><sheetData><row><c r='A1'/></row></sheetData></worksheet>", [], {})
    with pytest.raises(RefreshRefused, match="cell in a sheet part has no address"):
        patch_sheet(
            b'<worksheet><sheetData><row r="1"><c><v>1</v></c></row></sheetData></worksheet>',
            [],
            {},
        )


def test_an_empty_sheetdata_element_gets_the_new_cells():
    done = patch_sheet(
        b"<worksheet><sheetData/></worksheet>", [(1, 1, 1, 1)], {(1, 1): "<c r='A1'/>"}
    )
    assert b"<sheetData><row r=\"1\"><c r='A1'/></row></sheetData>" in done
