"""Strict, fixture-only reconstruction of the diagnosed restored witness."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import re
from posixpath import dirname, join, normpath
from urllib.parse import unquote

from rehab_excel.daily_input_switch_vba_reconstruction import (
    VBA_PART, NS, _require, _protected, _binding_xml,
)
from rehab_excel.daily_input_full_rollback_audit import _package_members
from rehab_excel.package_probe import WorkbookPackageProbe

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
CHAIN = "xl/calcChain.xml"
WORKBOOK_RELS = "xl/_rels/workbook.xml.rels"
CONTENT_TYPES = "[Content_Types].xml"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
DOC_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
CHAIN_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"
CHAIN_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"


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


def _remove_one_manifest_element(data, root, node, *, local_name, discriminator):
    """Delete one exact serialized element; all other bytes must survive."""
    # Preserve the whitespace/tail following the removed element exactly,
    # including manifests formatted over more than one line.
    siblings = list(root)
    index = siblings.index(node)
    if node.tail:
        if index:
            previous = siblings[index - 1]
            previous.tail = (previous.tail or "") + node.tail
        else:
            root.text = (root.text or "") + node.tail
    root.remove(node)
    matches = tuple(m for m in re.finditer(
        rb"<(?:[A-Za-z_][\w.-]*:)?" + local_name.encode() + rb"\b[^<>]*/>", data)
        if discriminator.encode() in m.group())
    _require(len(matches) == 1, "Ambiguous calculation chain declaration serialization")
    m = matches[0]
    result = data[:m.start()] + data[m.end():]
    _require(ET.tostring(ET.fromstring(result)) == ET.tostring(root),
             "Unexpected manifest delta when removing calculation chain")
    return result


def without_optional_calculation_chain(parts):
    """Return a separate package map with only the optional cache omitted.

    ISO/IEC 29500 allows reconstructing the calculation chain from formulas
    at load time. Do not copy questionable chain entries into the final
    fictional witness, change any formula or modify workbook calculation
    settings. Only its unique relationship and content-type override may
    disappear; everything else (including manifest bytes) stays exact.
    """
    _require(CHAIN in parts and ET.fromstring(parts[CHAIN]).tag == NS + "calcChain",
             "Expected calculation chain part missing or invalid")
    _require("xl/_rels/calcChain.xml.rels" not in parts
             and not any(n.casefold().startswith("_xmlsignatures/") for n in parts),
             "Unexpected calculation-chain relationships or package signatures")
    hits = []
    for name, data in parts.items():
        if not name.endswith(".rels"):
            continue
        root = ET.fromstring(data)
        _require(root.tag == REL_NS + "Relationships", "Invalid package relationship root")
        for node in root:
            _require(node.tag == REL_NS + "Relationship", "Invalid package relationship")
            target = unquote(node.get("Target", ""))
            resolved = normpath(target.lstrip("/") if target.startswith("/") else
                                join(dirname(dirname(name)), target))
            if node.get("Type") == CHAIN_REL or resolved.casefold() == CHAIN.casefold():
                hits.append((name, root, node))
    _require(len(hits) == 1, "Calculation chain relationship missing or ambiguous")
    name, root, node = hits[0]
    _require(name == WORKBOOK_RELS and node.get("Type") == CHAIN_REL
             and node.get("Target") in ("calcChain.xml", "/xl/calcChain.xml")
             and node.get("TargetMode") is None
             and set(node.attrib) == {"Id", "Type", "Target"}
             and bool(node.get("Id")), "Unexpected calculation chain relationship")
    rel_id = node.get("Id")
    _require(sum(e.get("Id") == rel_id for e in root) == 1,
             "Duplicate calculation chain relationship ID")
    book = ET.fromstring(parts["xl/workbook.xml"])
    _require(not any(value == rel_id for e in book.iter()
                     for key, value in e.attrib.items() if key.startswith(DOC_REL_NS)),
             "Calculation chain relationship explicitly referenced by workbook")
    rels = _remove_one_manifest_element(parts[name], root, node, local_name="Relationship",
                                       discriminator=CHAIN_REL)

    content = ET.fromstring(parts[CONTENT_TYPES])
    _require(content.tag == CT_NS + "Types", "Invalid package content types")
    overrides = [e for e in content if e.get("ContentType") == CHAIN_TYPE
                 or unquote(e.get("PartName", "")).casefold() == "/" + CHAIN.casefold()]
    _require(len(overrides) == 1 and overrides[0].tag == CT_NS + "Override"
             and overrides[0].attrib == {"PartName": "/" + CHAIN, "ContentType": CHAIN_TYPE},
             "Calculation chain content type missing or ambiguous")
    types = _remove_one_manifest_element(parts[CONTENT_TYPES], content, overrides[0],
                                        local_name="Override", discriminator=CHAIN_TYPE)
    result = dict(parts)
    del result[CHAIN]
    result[WORKBOOK_RELS] = rels
    result[CONTENT_TYPES] = types
    _require(set(parts) - set(result) == {CHAIN}
             and {n for n in result if result[n] != parts[n]} == {WORKBOOK_RELS, CONTENT_TYPES},
             "Unexpected optional cache removal scope")
    return result


def report_chain_delta(before, after, *, removed_formulas, current_formulas):
    """Counts only, not worksheet addresses or values; diagnostic, not authorization."""
    try:
        a, b = chain_entries(before), chain_entries(after)
    except Exception:
        print("CALC_CHAIN_ENTRY_DIAGNOSTIC=UNAVAILABLE")
        return
    print("CALC_CHAIN_ENTRIES_BEFORE=" + str(len(a)))
    print("CALC_CHAIN_ENTRIES_AFTER=" + str(len(b)))
    print("CALC_CHAIN_REMOVED=" + str(len(set(a) - set(b))))
    print("CALC_CHAIN_ADDED=" + str(len(set(b) - set(a))))
    print("CALC_CHAIN_REMOVED_WITH_FORMULA_RETAINED=" + str(len((set(a) - set(b)) - removed_formulas)))
    print("CALC_CHAIN_ENTRIES_WITHOUT_CURRENT_FORMULA=" + str(len(set(b) - current_formulas)))
    print("CALC_CHAIN_RETAINED_ATTRIBUTES_CHANGED=" + str(sum(a[k] != b[k] for k in set(a) & set(b))))


def verify_package(source, witness, *, approved_cells, omit_optional_chain=False):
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
    if omit_optional_chain is True:
        report_chain_delta(old[CHAIN], new[CHAIN], removed_formulas=removed_formulas,
                           current_formulas=current_formulas)
        # Prove both original package declarations can be removed cleanly;
        # original evidence stays untouched, and the writer will repeat the
        # exact proof on the final package map.
        without_optional_calculation_chain(old)
        without_optional_calculation_chain(new)
    else:
        verify_chain_delta(old[CHAIN], new[CHAIN], removed_formulas=removed_formulas,
                           current_formulas=current_formulas)
    return old, new, protected


def write_reconstructed(old, new, protected, witness, output, *, omit_optional_chain=False):
    expected = {**new, **{n: old[n] for n in protected}}
    if omit_optional_chain is True:
        expected = without_optional_calculation_chain(expected)
    with ZipFile(witness) as archive, Path(output).open("xb") as stream:
        with ZipFile(stream, "w") as dest:
            dest.comment = archive.comment
            for info in archive.infolist():
                if info.filename in expected:
                    dest.writestr(info, expected[info.filename])
    rebuilt, _ = _package_members(output, require_vba=True)
    _require(rebuilt == expected, "Reconstructed package differs")
    _require({n: x for n, x in rebuilt.items() if _protected(n)} ==
             {n: x for n, x in old.items() if _protected(n)}, "Original protected resources differ")
