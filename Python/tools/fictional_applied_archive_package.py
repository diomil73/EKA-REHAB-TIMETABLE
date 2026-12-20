"""Reconstruct the native-proven fictional archive without importing Excel drift.

Only existing literal digest/payload cells of the selected date may change.
The original package is the template. Shared string entries can be replaced
ONLY when every workbook reference to that entry is an approved archive cell.
No new rows, styles, formulas, archive history inference or positive phase.
"""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
import re

from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.daily_input_applied_archive import APPLIED_SHEET, applied_archive_rows
from rehab_excel.daily_input_full_rollback_audit import _package_members
from rehab_excel.daily_input_switch_vba_reconstruction import _require, _require_fictional_marker
from rehab_excel.package_probe import WorkbookPackageProbe
from tools.fictional_applied_replacement_package import final_package_map, identities

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SHARED = "xl/sharedStrings.xml"


def exact_archive_changes(update, today):
    before, after = applied_archive_rows(update.before), update.expected_rows
    _require(len(before) == len(after), "Fictional archive requires unchanged existing chunk layout")
    _require(any(row[0] == today.isoformat() for row in before),
             "Fictional archive target date missing")
    result = {}
    for row, (a, b) in enumerate(zip(before, after, strict=True), 2):
        _require(a[:3] == b[:3], "Fictional archive date/chunk identity changed")
        if a != b:
            _require(a[0] == today.isoformat(), "Other date archive row changed")
        for col, old, new in zip("DE", a[3:], b[3:], strict=True):
            if old != new:
                result[col + str(row)] = (old, new)
    # An already-current applied grid is an exact idempotent no-op, not a
    # reason to manufacture a write. All row identities and dates were checked.
    _require(bool(result) or before == after, "Invalid archive no-op")
    return result


def _simple_text(parent):
    _require(len(parent) == 1 and parent[0].tag == NS + "t" and not len(parent[0])
             and parent[0].text is not None, "Archive literal is not a simple text node")
    return parent[0].text


def _replace_text(raw, old, new):
    # Both canonical digest/payload strings are ASCII with no raw XML syntax.
    _require(all(type(v) is str and v.isascii() and len(v) <= 32767 and
                 all(ch not in v for ch in "<>&\r\n\t") for v in (old, new)),
             "Unexpected archive text encoding")
    pattern = rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)t(?:\s[^<>]*)?>(?P<value>[^<]*)</(?P=prefix)t>"
    matches = tuple(re.finditer(pattern, raw))
    _require(len(matches) == 1 and matches[0].group("value") == escape(old).encode("ascii"),
             "Serialized archive literal differs")
    match = matches[0]
    return raw[:match.start("value")] + escape(new).encode("ascii") + raw[match.end("value"):]


def _splice(raw, replacements):
    for start, end, value in sorted(replacements, reverse=True):
        raw = raw[:start] + value + raw[end:]
    return raw


def exact_literal_package(old, *, sheet_parts, archive_part, changes):
    """Pure package-map transformation, preserving all non-target bytes."""
    _require(archive_part in sheet_parts and all(re.fullmatch(r"[DE][2-9][0-9]*|[DE]1[0-9]+", k)
             for k in changes), "Invalid fictional archive cell scope")
    refs, cells = {}, {}
    for part in sheet_parts:
        root = ET.fromstring(old[part])
        for node in root.iter(NS + "c"):
            address = node.get("r")
            if node.get("t") == "s":
                value = node.find(NS + "v")
                _require(value is not None and value.text is not None and value.text.isdecimal(),
                         "Invalid shared string reference")
                refs.setdefault(int(value.text), []).append((part, address))
            if part == archive_part and address in changes:
                _require(address not in cells and node.find(NS+"f") is None, "Ambiguous archive literal cell")
                cells[address] = node
    _require(set(cells) == set(changes), "Missing exact archive literal cells")
    shared, inline = {}, {}
    for address, node in cells.items():
        a, b = changes[address]
        if node.get("t") == "s":
            index = int(node.find(NS+"v").text)
            _require(index not in shared or shared[index] == (a,b), "Conflicting shared-string update")
            shared[index] = (a,b)
        elif node.get("t") == "inlineStr":
            value = node.find(NS+"is")
            _require(value is not None and _simple_text(value) == a, "Inline archive prior literal differs")
            inline[address] = (a,b)
        else:
            _require(False, "Unsupported archive literal cell type")

    result = dict(old)
    if shared:
        root = ET.fromstring(old[SHARED])
        _require(root.tag == NS+"sst", "Invalid shared string root")
        items = root.findall(NS+"si")
        raw = old[SHARED]
        matches = tuple(re.finditer(rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)si(?:\s[^<>]*)?>.*?</(?P=prefix)si>", raw, re.DOTALL))
        _require(len(matches) == len(items), "Shared string serialization differs")
        edits = []
        for index, (a,b) in shared.items():
            _require(0 <= index < len(items) and _simple_text(items[index]) == a,
                     "Shared archive prior literal differs")
            _require(all(part == archive_part and address in changes and changes[address] == (a,b)
                         for part,address in refs.get(index, ())) and bool(refs.get(index)),
                     "Shared archive literal also referenced outside authorized archive cells")
            match = matches[index]
            edits.append((match.start(), match.end(), _replace_text(match.group(),a,b)))
        result[SHARED] = _splice(raw, edits)
        actual = ET.fromstring(result[SHARED])
        for index,(a,b) in shared.items():
            items[index][0].text = b
        _require(ET.tostring(root) == ET.tostring(actual), "Unexpected shared string structural delta")
    if inline:
        raw = old[archive_part]
        # Match an existing nonempty cell only; the original opening/closing
        # element, style attributes and all other worksheet bytes are retained.
        pattern = rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)c\b(?P<attrs>[^<>]*?)(?<!/)>.*?</(?P=prefix)c>"
        matches = tuple(re.finditer(pattern, raw, re.DOTALL))
        edits = []
        for address, (a,b) in inline.items():
            hits = [m for m in matches if re.search(rb"\br=[\"']"+address.encode()+rb"[\"']", m.group("attrs"))]
            _require(len(hits) == 1, "Inline archive cell serialization differs")
            match = hits[0]
            edits.append((match.start(), match.end(), _replace_text(match.group(),a,b)))
        result[archive_part] = _splice(raw, edits)
        root = ET.fromstring(old[archive_part])
        for node in root.iter(NS+"c"):
            if node.get("r") in inline:
                node.find(NS+"is")[0].text = inline[node.get("r")][1]
        _require(ET.tostring(root) == ET.tostring(ET.fromstring(result[archive_part])),
                 "Unexpected inline archive structural delta")
    _require(set(result) == set(old) and
             {k for k in old if old[k] != result[k]} <= {archive_part, SHARED},
             "Archive reconstruction escaped exact member scope")
    return result


def reconstruct_archive(source, witness, output, *, changes):
    source, witness, output = (Path(p) for p in (source, witness, output))
    _require(not any(p.is_symlink() for p in (source,witness,output)) and not output.exists()
        and source.parent.name.startswith("DIOMIL_SYNTHETIC_REPLACEMENT_")
        and witness.parent == output.parent and output.parent.name.startswith("DIOMIL_SYNTHETIC_ARCHIVE_")
        and source.parent.parent == witness.parent.parent, "Isolated fictional archive paths required")
    before, saved = file_sha256(source), file_sha256(witness)
    for path in (source,witness):
        _require_fictional_marker(path)
        assert_application_contract(path)
    old,_ = _package_members(source,require_vba=True)
    new,_ = _package_members(witness,require_vba=True)
    a,b = WorkbookPackageProbe(source),WorkbookPackageProbe(witness)
    # Inspect the witness's exact nonarchive business scope and drawing/resource
    # drift, but do not import ANY of its reserialized package members.
    final_package_map(old,new,old_probe=a,new_probe=b,approved_cells={APPLIED_SHEET:set(changes)},
        preserved_geometry_resume=True)
    expected = exact_literal_package(old,sheet_parts={a.sheet_part(n) for n in a.sheet_names},
        archive_part=a.sheet_part(APPLIED_SHEET),changes=changes)
    with ZipFile(source) as archive, output.open("xb") as stream:
        with ZipFile(stream,"w") as dest:
            dest.comment=archive.comment
            for info in archive.infolist():
                dest.writestr(info,expected[info.filename])
    rebuilt,_ = _package_members(output,require_vba=True)
    _require(rebuilt == expected,"Exact original package reconstruction differs")
    c=WorkbookPackageProbe(output)
    for name in a.sheet_names:
        before_cells,after_cells=identities(a,name),identities(c,name)
        delta={k for k in set(before_cells)|set(after_cells) if before_cells.get(k)!=after_cells.get(k)}
        _require(delta==(set(changes) if name==APPLIED_SHEET else set()),"Reconstructed archive cell scope differs")
    for address,(old_value,new_value) in changes.items():
        _require(c.typed_cell_values(APPLIED_SHEET).get(address)==new_value,"Reconstructed archive literal differs")
    _require(file_sha256(source)==before and file_sha256(witness)==saved,"Original archive evidence changed")
    print("ALL_NONARCHIVE_PACKAGE_AND_CELL_SCOPE_EXACT=GREEN")
