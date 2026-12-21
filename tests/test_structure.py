"""Every file xlpivot saves is a sound package, and its pivot parts match the ECMA-376 schema."""

import posixpath
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest
from conftest import read_zip

ROOT = Path(__file__).resolve().parent.parent
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"


def test_zip_is_sound(built):
    z = read_zip(built[0])
    assert z.testzip() is None
    assert len(z.namelist()) == len(set(z.namelist()))


def test_every_relationship_resolves(built):
    z = read_zip(built[0])
    names = set(z.namelist())
    for rels in (n for n in names if n.endswith(".rels")):
        base = posixpath.dirname(posixpath.dirname(rels))
        for rel in ET.fromstring(z.read(rels)):
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            full = target[1:] if target.startswith("/") else posixpath.join(base, target)
            assert posixpath.normpath(full) in names, f"{rels} points at missing {target}"


def test_content_types_are_complete(built):
    z = read_zip(built[0])
    root = ET.fromstring(z.read("[Content_Types].xml"))
    defaults = {d.get("Extension") for d in root.findall(CT + "Default")}
    overrides = [o.get("PartName") for o in root.findall(CT + "Override")]
    assert len(overrides) == len(set(overrides))
    for name in z.namelist():
        if name == "[Content_Types].xml":
            continue
        ext = name.rsplit(".", 1)[-1]
        assert "/" + name in overrides or ext in defaults, f"no content type for {name}"
    for name in z.namelist():
        if re.match(
            r"xl/pivot(Tables/pivotTable|Cache/pivotCache(Definition|Records))\d+\.xml$", name
        ):
            assert "/" + name in overrides


def test_pivot_parts_are_wired_together(built):
    z = read_zip(built[0])
    names = z.namelist()
    tables = [n for n in names if re.match(r"xl/pivotTables/pivotTable\d+\.xml$", n)]
    caches = [n for n in names if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", n)]
    workbook_xml = ET.fromstring(z.read("xl/workbook.xml"))
    registered = [c.get("cacheId") for c in workbook_xml.findall(".//{*}pivotCache")]
    assert len(registered) == len(set(registered)) == len(caches)
    for t in tables:
        root = ET.fromstring(z.read(t))
        assert root.get("cacheId") in registered
        rels = ET.fromstring(z.read(f"xl/pivotTables/_rels/{posixpath.basename(t)}.rels"))
        assert [r.get("Type").rsplit("/", 1)[-1] for r in rels] == ["pivotCacheDefinition"]
    for c in caches:
        rels = ET.fromstring(z.read(f"xl/pivotCache/_rels/{posixpath.basename(c)}.rels"))
        assert [r.get("Type").rsplit("/", 1)[-1] for r in rels] == ["pivotCacheRecords"]
        definition = ET.fromstring(z.read(c))
        records = ET.fromstring(z.read(c.replace("Definition", "Records")))
        assert int(definition.get("recordCount")) == int(records.get("count")) == len(records)


def _schema():
    from lxml import etree

    xsd = ROOT / "_local" / "research" / "ecma" / "xsd" / "sml.xsd"
    if not xsd.exists():
        pytest.skip("The ECMA-376 schemas are not available. They stay out of the repository.")
    return etree.XMLSchema(etree.parse(str(xsd)))


def test_pivot_parts_validate_against_ecma_schema(built):
    from lxml import etree

    schema = _schema()
    main_t = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    main_s = "http://purl.oclc.org/ooxml/spreadsheetml/main"
    rel_t = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel_s = "http://purl.oclc.org/ooxml/officeDocument/relationships"
    z = read_zip(built[0])
    parts = [n for n in z.namelist() if re.match(r"xl/pivot(Tables|Cache)/pivot\w+\d+\.xml$", n)]
    assert parts
    for name in parts:
        raw = z.read(name).decode().replace(main_t, main_s).replace(rel_t, rel_s)
        doc = etree.fromstring(raw.encode())
        assert schema.validate(doc), f"{name}: {schema.error_log.last_error}"
