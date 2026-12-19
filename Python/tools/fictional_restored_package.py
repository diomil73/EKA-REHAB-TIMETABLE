"""Strict, fixture-only reconstruction of the diagnosed restored witness."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import re

from rehab_excel.daily_input_switch_vba_reconstruction import (
    VBA_PART, NS, _require, _protected, _binding_xml,
)
from rehab_excel.daily_input_full_rollback_audit import _package_members
from rehab_excel.package_probe import WorkbookPackageProbe

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
CHAIN = "xl/calcChain.xml"


def verify_anchor_delta(before, after):
    """Precisely two anchors, each with only its from/to row text edited."""
    a, b = ET.fromstring(before), ET.fromstring(after)
    _require(a.tag == b.tag == XDR + "wsDr", "Unexpected drawing root")
    anchors = a.findall(XDR + "twoCellAnchor")
    other = b.findall(XDR + "twoCellAnchor")
    _require(len(anchors) == len(other) == 2, "Unexpected drawing anchor count")
    for x, y in zip(anchors, other, strict=True):
        for marker in ("from", "to"):
            xp, yp = x.findall(XDR + marker), y.findall(XDR + marker)
            _require(len(xp) == len(yp) == 1, "Ambiguous anchor marker")
            xr, yr = xp[0].findall(XDR + "row"), yp[0].findall(XDR + "row")
            _require(len(xr) == len(yr) == 1, "Ambiguous anchor row")
            values = xr[0].text, yr[0].text
            _require(all(v is not None and re.fullmatch(r"[0-9]+", v)
                         and 0 <= int(v) < 1048576 for v in values)
                     and values[0] != values[1], "Unexpected drawing row delta")
            yr[0].text = xr[0].text
    _require(ET.tostring(a) == ET.tostring(b), "Drawing changed beyond four row texts")


def chain_entries(data):
    root = ET.fromstring(data)
    _require(root.tag == NS + "calcChain" and not root.attrib, "Unexpected calculation chain")
    result = {}
    sheet_id = None
    for node in root:
        _require(node.tag == NS + "c" and not len(node) and not (node.text or "").strip(),
                 "Unexpected calculation chain entry")
        sheet_id = node.get("i", sheet_id)
        address = node.get("r")
        _require(sheet_id is not None and address is not None, "Missing calculation chain key")
        key = (sheet_id, address.upper())
        _require(key not in result, "Duplicate calculation chain entry")
        result[key] = {k: v for k, v in node.attrib.items() if k not in ("i", "r")}
    return result


def verify_chain_delta(before, after, *, removed_formulas, current_formulas):
    a, b = chain_entries(before), chain_entries(after)
    removed = set(a) - set(b)
    _require(bool(removed) and removed <= removed_formulas
             and set(b) <= current_formulas and set(b) <= set(a)
             and all(a[k] == v for k, v in b.items())
             and not (removed_formulas & set(b)), "Unexpected calculation chain delta")


def verify_package(source, witness, *, approved_cells):
    old, _ = _package_members(source, require_vba=True)
    new, _ = _package_members(witness, require_vba=True)
    _require(set(old) == set(new), "Package membership changed")
    changed = {n for n in old if old[n] != new[n]}
    protected = {n for n in changed if _protected(n)}
    drawings = {n for n in protected if re.fullmatch(r"xl/drawings/drawing[0-9]+\.xml", n)}
    _require(len(drawings) == 1 and protected == drawings | {VBA_PART},
             "Unexpected protected resource delta")
    drawing = next(iter(drawings))
    verify_anchor_delta(old[drawing], new[drawing])
    a, b = WorkbookPackageProbe(source), WorkbookPackageProbe(witness)
    _require(a.sheet_names == b.sheet_names, "Sheet membership changed")
    sheet_parts = set()
    book = ET.fromstring(old["xl/workbook.xml"])
    sheet_ids = {node.get("name"): node.get("sheetId") for node in book.find(NS + "sheets")}
    removed_formulas, current_formulas = set(), set()
    for name in a.sheet_names:
        part = a.sheet_part(name)
        _require(part == b.sheet_part(name), "Sheet mapping changed")
        sheet_parts.add(part)
        _require(_binding_xml(old[part], workbook=False) == _binding_xml(new[part], workbook=False),
                 "Worksheet VBA/control binding changed")
        af, bf = a.formula_cells(name), b.formula_cells(name)
        av, bv = a.typed_cell_values(name), b.typed_cell_values(name)
        # Compare typed literals and formula source, not recalculated caches.
        def identities(values, formulas):
            return {**{k: (type(v), v) for k, v in values.items() if k not in formulas and v != ""},
                    **{k: ("formula", v) for k, v in formulas.items()}}
        ai, bi = identities(av, af), identities(bv, bf)
        actual = {k for k in set(ai) | set(bi) if ai.get(k) != bi.get(k)}
        _require(actual <= approved_cells.get(name, set()), "Unexpected cell delta: " + name)
        removed_formulas.update((sheet_ids[name], k) for k in set(af) - set(bf))
        current_formulas.update((sheet_ids[name], k) for k in bf)
    _require(_binding_xml(old["xl/workbook.xml"], workbook=True) ==
             _binding_xml(new["xl/workbook.xml"], workbook=True), "Workbook VBA/sheet binding changed")
    _require(changed <= sheet_parts | protected | {CHAIN, "xl/workbook.xml", "xl/styles.xml",
                  "xl/sharedStrings.xml", "docProps/core.xml"}, "Unexpected package delta")
    _require(CHAIN in changed, "Expected calculation chain delta absent")
    verify_chain_delta(old[CHAIN], new[CHAIN], removed_formulas=removed_formulas,
                       current_formulas=current_formulas)
    return old, new, protected


def write_reconstructed(old, new, protected, witness, output):
    expected = {**new, **{n: old[n] for n in protected}}
    with ZipFile(witness) as archive, Path(output).open("xb") as stream:
        with ZipFile(stream, "w") as dest:
            dest.comment = archive.comment
            for info in archive.infolist():
                dest.writestr(info, expected[info.filename])
    rebuilt, _ = _package_members(output, require_vba=True)
    _require(rebuilt == expected, "Reconstructed package differs")
    _require({n: x for n, x in rebuilt.items() if _protected(n)} ==
             {n: x for n, x in old.items() if _protected(n)}, "Original protected resources differ")
