"""Value-free refinement of private V5 worksheet XML privacy flags.

Counts only fixed roles (cell payload, worksheet structure, formatting,
drawing anchors, other), matching detector class and field location.
No sheet IDs, XML names, values, paths, coordinates, VBA or patient data printed.
No change to the workbook or acceptance status.
"""
from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from tools.classify_private_v5_xml_field_context_readonly import (
    EXPECTED_SHA256, PRIVATE_ROOT_NAME, RULES, _DETECTORS, sha, audit as prior_audit,
    SafetyStop, _local, _category,
)

# Explicit static output labels; never derive label from XML content/attributes.
ROLES = (
    "CELL_VALUE", "CELL_FORMULA", "CELL_TEXT", "CELL_ATTRIBUTE",
    "ROW_COLUMN_ATTRIBUTE", "FORMATTING_OR_STYLE", "DRAWING_ANCHOR",
    "WORKSHEET_STRUCTURE", "UNCLASSIFIED_XML",
)
KINDS = ("TEXT", "TAIL", "ATTRIBUTE")
CELL_CONTAINERS = frozenset(("c", "is", "si", "r", "inlineStr".casefold()))
ROW_COLUMN_CONTAINERS = frozenset(("row", "col", "cols", "dimension"))
STYLE_CONTAINERS = frozenset((
    "conditionalformatting", "cfRule".casefold(), "dxf", "xf", "style",
    "numfmt", "numfmts", "format", "alignment", "border", "fill", "font",
))
DRAWING_CONTAINERS = frozenset((
    "drawing", "legacydrawing", "twoCellAnchor".casefold(), "oneCellAnchor".casefold(),
    "absoluteanchor", "from", "to", "xdr",
))
STRUCTURAL_CONTAINERS = frozenset((
    "worksheet", "sheetviews", "sheetview", "pane", "selection",
    "mergecells", "mergecell", "sheetformatpr", "printoptions", "pagesetup",
    "pageMargins".casefold(), "sheetpr", "sheetprotection", "definedname",
    "hyperlinks", "hyperlink", "datavalidations", "datavalidation", "autofilter",
    "tableparts", "tablepart",
))


def role(path: tuple[str, ...], field: str, kind: str) -> str:
    """Use actual element ancestry, not only the leaf name.

    Do not identify arbitrary <v> or <f> tags as cell payloads unless inside a
    worksheet cell. Everything unknown stays explicitly unclassified.
    """
    parts = tuple(_local(p) for p in path)
    leaf = parts[-1]
    if "c" in parts:
        if kind != "ATTRIBUTE":
            if leaf == "v":
                return "CELL_VALUE"
            if leaf == "f":
                return "CELL_FORMULA"
            if leaf in ("t", "text"):
                return "CELL_TEXT"
        return "CELL_ATTRIBUTE"
    if any(p in ROW_COLUMN_CONTAINERS for p in parts):
        return "ROW_COLUMN_ATTRIBUTE" if kind == "ATTRIBUTE" else "WORKSHEET_STRUCTURE"
    if any(p in STYLE_CONTAINERS for p in parts):
        return "FORMATTING_OR_STYLE"
    if any(p in DRAWING_CONTAINERS for p in parts):
        return "DRAWING_ANCHOR"
    if any(p in STRUCTURAL_CONTAINERS for p in parts):
        return "WORKSHEET_STRUCTURE"
    return "UNCLASSIFIED_XML"


def classify_worksheet_xml(data: bytes) -> Counter[tuple[str, str, str]]:
    """One count per matching detector per XML field, including tail and attr."""
    counts: Counter[tuple[str, str, str]] = Counter()
    root = ET.fromstring(data)

    def visit(element, ancestors: tuple[str, ...]) -> None:
        path = (*ancestors, element.tag)
        for kind, field, value in (
            ("TEXT", "", element.text or ""),
            ("TAIL", "", element.tail or ""),
            *(( "ATTRIBUTE", key, value) for key, value in element.attrib.items()),
        ):
            context = role(path, field, kind)
            for name, regex in _DETECTORS.items():
                if regex.search(value):
                    counts[(context, kind, name)] += 1
        for child in element:
            visit(child, path)

    visit(root, ())
    return counts


def audit(source: Path, private_root: Path) -> tuple[Counter[tuple[str, str, str]], int]:
    if (private_root.is_symlink() or source.is_symlink()
            or private_root.resolve().name != PRIVATE_ROOT_NAME
            or source.resolve().parent != private_root.resolve()
            or source.suffix.casefold() != ".xlsm"
            or ROOT in source.resolve().parents):
        raise SafetyStop("private_path_rejected")
    if sha(source) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")

    # Exact original scan and category/rule reconciliation. Never relax it.
    old, flagged = prior_audit(source, private_root)
    counts: Counter[tuple[str, str, str]] = Counter()
    with zipfile.ZipFile(source) as archive:
        for member in archive.infolist():
            if _category(member.filename) != "worksheets" or not member.filename.casefold().endswith(".xml"):
                continue
            counts.update(classify_worksheet_xml(archive.read(member)))

    for name in RULES:
        seen = sum(value for (context, kind, rule), value in counts.items() if rule == name)
        expected = sum(old[("worksheets", context, name)] for context in (
            "CELL_VALUE", "CELL_FORMULA", "CELL_TEXT",
            "CHART_DATA_OR_REFERENCE", "DRAWING_GEOMETRY", "DRAWING_TEXT_OR_PROPERTY",
            "WORKBOOK_METADATA", "OTHER_XML_FIELD",
        ))
        if seen != expected:
            raise SafetyStop("worksheet_context_counts_inconsistent")
    if sha(source) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_changed")
    return counts, flagged


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--workbook", type=Path, required=True)
    p.add_argument("--private-root", type=Path, required=True)
    args = p.parse_args()
    try:
        counts, flagged = audit(args.workbook, args.private_root)
        print("V5_WORKSHEET_XML_FIELD_TRIAGE=COMPLETE")
        print("ORIGINAL_SCANNER_FLAGGED_FIELDS=" + str(flagged))
        for context in ROLES:
            for kind in KINDS:
                for detector in RULES:
                    n = counts[(context, kind, detector)]
                    if n:
                        print("FIELD_" + context + "_" + kind + "_" + detector.upper() + "=" + str(n))
        print("ALL_VALUES_REDACTED=YES")
        print("UNKNOWN_FIELDS_NOT_DISMISSED=YES")
        print("OPAQUE_VBA_REVIEW_REQUIRED=YES")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("SOURCE_HASH_UNCHANGED=YES")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except Exception as exc:
        # No raw exceptions, XML field names, values, paths or patient details.
        code = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("V5_WORKSHEET_XML_FIELD_TRIAGE=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
