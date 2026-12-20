"""Preserve original resources after a fictional replacement's one native Save."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import re

from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.daily_input_full_rollback_audit import _package_members
from rehab_excel.daily_input_switch_vba_reconstruction import (
    VBA_PART, _require, _protected, _binding_xml, _native_vba_inventory, _require_fictional_marker,
)
from rehab_excel.package_probe import WorkbookPackageProbe
from tools.fictional_restored_package import CHAIN, XDR, without_optional_calculation_chain


def verify_row_position_only(before, after):
    """Allow only row-coordinate serialization drift; discard the changed drawing."""
    a, b = ET.fromstring(before), ET.fromstring(after)
    _require(a.tag == b.tag == XDR + "wsDr", "Unexpected drawing root")
    anchors, other = a.findall(XDR + "twoCellAnchor"), b.findall(XDR + "twoCellAnchor")
    _require(len(anchors) == len(other) == 2, "Unexpected drawing anchor count")
    for x, y in zip(anchors, other, strict=True):
        for marker in ("from", "to"):
            xp, yp = x.findall(XDR + marker), y.findall(XDR + marker)
            _require(len(xp) == len(yp) == 1, "Ambiguous anchor marker")
            xr, yr = xp[0].findall(XDR + "row"), yp[0].findall(XDR + "row")
            _require(len(xr) == len(yr) == 1, "Ambiguous anchor row")
            _require(all(v is not None and re.fullmatch(r"[0-9]+", v)
                         and 0 <= int(v) < 1048576 for v in (xr[0].text, yr[0].text)),
                     "Invalid drawing row")
            yr[0].text = xr[0].text
    _require(ET.tostring(a) == ET.tostring(b), "Unexpected drawing/control delta")


A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def verify_anchor_geometry_only(before, after):
    """Fixture-only continuation: inspect every node; allow bounded geometry.

    The native drawing is never retained. The final package uses the original
    drawing bytes; any other XML difference (including shape text, names,
    links, macro bindings, control IDs, style and nongeometry attributes)
    remains a hard stop. Report paths and counts, never attribute values.
    """
    left, right = ET.fromstring(before), ET.fromstring(after)
    _require(left.tag == right.tag == XDR + "wsDr", "Unexpected drawing root")
    _require(len(left.findall(XDR + "twoCellAnchor")) ==
             len(right.findall(XDR + "twoCellAnchor")) == 2, "Unexpected drawing anchor count")
    for root in (left, right):
        for anchor in root.findall(XDR + "twoCellAnchor"):
            for marker in ("from", "to"):
                nodes = anchor.findall(XDR + marker)
                _require(len(nodes) == 1 and len(nodes[0].findall(XDR + "row")) == 1,
                         "Ambiguous anchor marker")
    geometry, unexpected = [], []

    def numeric(value, minimum, maximum):
        return (value is not None and re.fullmatch(r"-?[0-9]+", value)
                and len(value) <= 21 and minimum <= int(value) <= maximum)

    def visit(x, y, tags, path):
        if x.tag != y.tag:
            unexpected.append(path + " TAG_CHANGED")
            return
        attrs = set(x.attrib) | set(y.attrib)
        shape_transform = tags in (
            (XDR+"wsDr", XDR+"twoCellAnchor", XDR+"sp", XDR+"spPr", A+"xfrm", A+"off"),
            (XDR+"wsDr", XDR+"twoCellAnchor", XDR+"sp", XDR+"spPr", A+"xfrm", A+"ext"),
        )
        for attr in sorted(attrs):
            if x.get(attr) == y.get(attr):
                continue
            bounds = None
            if shape_transform and x.tag == A+"off" and attr in ("x", "y"):
                bounds = (-(2**63), 2**63-1)
            elif shape_transform and x.tag == A+"ext" and attr in ("cx", "cy"):
                bounds = (0, 2**63-1)
            label = path + "/@" + attr.rsplit("}", 1)[-1]
            if bounds and all(numeric(v, *bounds) for v in (x.get(attr), y.get(attr))):
                geometry.append(label)
            else:
                unexpected.append(label + " ATTRIBUTE_CHANGED")
        if x.text != y.text:
            bounds = None
            if (len(tags) == 4 and tags[:2] == (XDR+"wsDr", XDR+"twoCellAnchor")
                    and tags[2] in (XDR+"from", XDR+"to") and not len(x) and not len(y)):
                bounds = {
                    XDR+"row": (0, 1048575), XDR+"col": (0, 16383),
                    XDR+"rowOff": (0, 2**63-1), XDR+"colOff": (0, 2**63-1),
                }.get(x.tag)
            if bounds and all(numeric(v, *bounds) for v in (x.text, y.text)):
                geometry.append(path)
            else:
                unexpected.append(path + " TEXT_CHANGED")
        if x.tail != y.tail:
            unexpected.append(path + " TAIL_CHANGED")
        if len(x) != len(y):
            unexpected.append(path + " CHILD_COUNT_CHANGED")
        for index, (xc, yc) in enumerate(zip(x, y), 1):
            visit(xc, yc, tags + (xc.tag,), path + "/" + xc.tag.rsplit("}",1)[-1] + f"[{index}]")
    visit(left, right, (left.tag,), "/wsDr")
    print("DRAWING_GEOMETRY_DELTA_COUNT=" + str(len(geometry)))
    for path in geometry[:32]:
        print("DRAWING_GEOMETRY_DELTA=" + path)
    print("DRAWING_OTHER_DELTA_COUNT=" + str(len(unexpected)))
    for path in unexpected[:32]:
        print("DRAWING_OTHER_DELTA=" + path)
    _require(not unexpected, "Unexpected nongeometry drawing/control delta")


def identities(probe, sheet):
    formulas = probe.formula_cells(sheet)
    values = probe.typed_cell_values(sheet)
    return {**{k: (type(v), v) for k, v in values.items() if k not in formulas and v != ""},
            **{k: ("formula", v) for k, v in formulas.items()}}


def final_package_map(old, new, *, old_probe, new_probe, approved_cells, preserved_geometry_resume=False):
    # The accepted source explicitly omits this optional cache. A new native
    # Save may recreate it. Omit only the validated cache + two declarations.
    _require(CHAIN not in old, "Expected accepted cache-free source")
    if CHAIN in new:
        new = without_optional_calculation_chain(new)
    _require(set(old) == set(new), "Replacement changed package membership")
    changed = {n for n in old if old[n] != new[n]}
    protected = {n for n in changed if _protected(n)}
    allowed_drawings = {n for n in protected if re.fullmatch(r"xl/drawings/drawing[0-9]+\.xml", n)}
    _require(len(allowed_drawings) <= 1 and protected <= allowed_drawings | {VBA_PART},
             "Unexpected replacement protected-resource delta")
    for drawing in sorted(allowed_drawings):
        print("PROTECTED_DRAWING_DELTA=" + drawing)
        if preserved_geometry_resume is True:
            verify_anchor_geometry_only(old[drawing], new[drawing])
        else:
            verify_row_position_only(old[drawing], new[drawing])
    _require(old_probe.sheet_names == new_probe.sheet_names, "Sheet membership changed")
    sheet_parts = set()
    for sheet in old_probe.sheet_names:
        part = old_probe.sheet_part(sheet)
        _require(part == new_probe.sheet_part(sheet), "Sheet mapping changed")
        sheet_parts.add(part)
        _require(_binding_xml(old[part], workbook=False) == _binding_xml(new[part], workbook=False),
                 "Worksheet VBA/control binding changed")
        a, b = identities(old_probe, sheet), identities(new_probe, sheet)
        delta = {k for k in set(a) | set(b) if a.get(k) != b.get(k)}
        _require(delta <= approved_cells.get(sheet, set()), "Unexpected cell delta: " + sheet)
    _require(_binding_xml(old["xl/workbook.xml"], workbook=True) ==
             _binding_xml(new["xl/workbook.xml"], workbook=True), "Workbook VBA/sheet binding changed")
    _require(changed <= sheet_parts | protected | {"xl/workbook.xml", "xl/styles.xml",
                  "xl/sharedStrings.xml", "docProps/core.xml"}, "Unexpected package delta after cache omission")
    return {**new, **{n: old[n] for n in protected}}


def reconstruct_applied_witness(source, witness, output, *, approved_cells, preserved_geometry_resume=False):
    source, witness, output = (Path(p) for p in (source, witness, output))
    _require(not any(p.is_symlink() for p in (source, witness, output)) and not output.exists()
             and witness.parent == output.parent and witness.parent.name.startswith("DIOMIL_SYNTHETIC_REPLACEMENT_")
             and source.parent.name.startswith("DIOMIL_SYNTHETIC_REPLAN_")
             and source.parent.parent == witness.parent.parent
             and len({source.resolve(), witness.resolve(), output.resolve()}) == 3,
             "Separate fictional reconstruction required")
    before, saved = file_sha256(source), file_sha256(witness)
    for path in (source, witness):
        _require_fictional_marker(path)
        assert_application_contract(path)
    old, _ = _package_members(source, require_vba=True)
    new, _ = _package_members(witness, require_vba=True)
    expected = final_package_map(old, new, old_probe=WorkbookPackageProbe(source),
        new_probe=WorkbookPackageProbe(witness), approved_cells=approved_cells,
        preserved_geometry_resume=preserved_geometry_resume)
    inventory = _native_vba_inventory(source)
    _require(bool(inventory) and inventory == _native_vba_inventory(witness), "Native VBA source/type mismatch")
    with ZipFile(witness) as archive, output.open("xb") as stream:
        with ZipFile(stream, "w") as dest:
            dest.comment = archive.comment
            for info in archive.infolist():
                if info.filename in expected:
                    dest.writestr(info, expected[info.filename])
    rebuilt, _ = _package_members(output, require_vba=True)
    _require(rebuilt == expected and {n: v for n, v in rebuilt.items() if _protected(n)} ==
             {n: v for n, v in old.items() if _protected(n)}, "Exact reconstructed resource mismatch")
    digest = file_sha256(output)
    _require_fictional_marker(output)
    assert_application_contract(output)
    _require(inventory == _native_vba_inventory(output) and file_sha256(output) == digest
             and file_sha256(source) == before and file_sha256(witness) == saved, "Preserved artifact changed")
    print("ORIGINAL_VBA_AND_DRAWING_EXACT=GREEN")
    print("REPLACEMENT_CELL_SCOPE=GREEN")
