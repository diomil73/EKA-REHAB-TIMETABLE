"""Read-only, value-free audit of flagged V5 worksheet XML attributes.

Uses validated package and prior 21-field ancestry classification. Attributes
are grouped by known OOXML element + attribute role, not by their raw
values, text, file names, cell coordinates or patient details. Anything
unrecognized remains UNKNOWN_REVIEW; nothing is cleared as harmless.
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

from tools.classify_private_v5_worksheet_xml_fields_readonly import (
    EXPECTED_SHA256, PRIVATE_ROOT_NAME, RULES, _DETECTORS, sha,
    audit as previous_audit, SafetyStop, _local, _category,
)

# Only common OOXML schema field roles; no clinical-content inference.
ROLES = (
    "RANGE_REFERENCE", "LAYOUT_GEOMETRY", "PRINT_OR_VIEW_SETTING",
    "PROTECTION_OR_VALIDATION", "DRAWING_OR_RELATIONSHIP_REFERENCE",
    "STYLE_OR_FORMATTING", "OTHER_KNOWN_SCHEMA", "UNKNOWN_REVIEW",
)

# Deterministic known (element, attribute) pairs. Unknown is never ignored.
REFERENCE = {
    ("dimension", "ref"), ("mergecell", "ref"), ("autofilter", "ref"),
    ("conditionalformatting", "sqref"), ("datavalidation", "sqref"),
    ("hyperlink", "ref"), ("selection", "sqref"), ("selection", "activecell"),
    ("pane", "topleftcell"), ("sheetview", "topleftcell"),
    ("tablepart", "id"), ("drawing", "id"), ("legacydrawing", "id"),
}
GEOMETRY = {
    ("col", "min"), ("col", "max"), ("col", "width"),
    ("row", "r"), ("row", "ht"), ("sheetformatpr", "defaultrowheight"),
    ("sheetformatpr", "defaultcolwidth"), ("pageMargins".casefold(), "top"),
    ("pageMargins".casefold(), "bottom"), ("pageMargins".casefold(), "left"),
    ("pageMargins".casefold(), "right"), ("pageMargins".casefold(), "header"),
    ("pageMargins".casefold(), "footer"),
}
PRINT_VIEW_ELEMENTS = frozenset((
    "sheetview", "pane", "selection", "printoptions", "pagesetup",
    "sheetformatpr", "sheetpr", "pagebreaks", "rowbreaks", "colbreaks",
))
PROTECTION_ELEMENTS = frozenset((
    "sheetprotection", "datavalidation", "datavalidations",
    "protectedrange", "protectedranges",
))
DRAWING_ELEMENTS = frozenset(("drawing", "legacydrawing", "oleobject", "control", "controls"))
STYLE_ELEMENTS = frozenset((
    "col", "row", "conditionalformatting", "cfrule", "dxf", "xf", "style",
    "ext", "extlst",
))
KNOWN_STRUCTURAL_ELEMENTS = frozenset((
    "worksheet", "sheetviews", "sheetview", "pane", "selection",
    "dimension", "mergecells", "mergecell", "sheetformatpr", "pagebreaks",
    "rowbreaks", "colbreaks", "printoptions", "pagesetup", "pagemargins",
    "sheetpr", "sheetprotection", "autofilter", "hyperlink", "hyperlinks",
    "datavalidations", "datavalidation", "tableparts", "tablepart",
    "drawing", "legacydrawing", "row", "col", "cols", "conditionalformatting",
    "cfrule", "oleobject", "control", "controls", "ext", "extlst",
))


def attribute_role(element: str, attribute: str) -> str:
    """Fixed role for *the pair*, never raw attribute value or patient data."""
    leaf, attr = _local(element), _local(attribute)
    if (leaf, attr) in REFERENCE:
        return "RANGE_REFERENCE"
    if (leaf, attr) in GEOMETRY:
        return "LAYOUT_GEOMETRY"
    if leaf in PRINT_VIEW_ELEMENTS:
        return "PRINT_OR_VIEW_SETTING"
    if leaf in PROTECTION_ELEMENTS:
        return "PROTECTION_OR_VALIDATION"
    if leaf in DRAWING_ELEMENTS:
        return "DRAWING_OR_RELATIONSHIP_REFERENCE"
    if leaf in STYLE_ELEMENTS:
        return "STYLE_OR_FORMATTING"
    if leaf in KNOWN_STRUCTURAL_ELEMENTS:
        return "OTHER_KNOWN_SCHEMA"
    return "UNKNOWN_REVIEW"


def classify_xml_attributes(data: bytes) -> Counter[tuple[str, str]]:
    counts: Counter[tuple[str, str]] = Counter()
    root = ET.fromstring(data)
    for element in root.iter():
        for attr, value in element.attrib.items():
            bucket = attribute_role(element.tag, attr)
            for rule, pattern in _DETECTORS.items():
                if pattern.search(value):
                    counts[(bucket, rule)] += 1
    return counts


def audit(source: Path, private_root: Path) -> Counter[tuple[str, str]]:
    root, target = private_root.resolve(), source.resolve()
    if (private_root.is_symlink() or source.is_symlink()
            or root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or target.parent != root or target.suffix.casefold() != ".xlsm"
            or ROOT in target.parents):
        raise SafetyStop("private_path_rejected")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")

    # Reuse prior full OPC, private-path, hash and structural classification.
    previous, flagged = previous_audit(source, private_root)
    for rule in RULES:
        if sum(n for (_, kind, name), n in previous.items()
               if kind != "ATTRIBUTE" and name == rule):
            raise SafetyStop("unexpected_nonattribute_worksheet_finding")

    counts: Counter[tuple[str, str]] = Counter()
    with zipfile.ZipFile(target) as archive:
        for member in archive.infolist():
            if (_category(member.filename) == "worksheets"
                    and member.filename.casefold().endswith(".xml")):
                counts.update(classify_xml_attributes(archive.read(member)))

    for rule in RULES:
        expected = sum(n for (_, kind, name), n in previous.items()
                       if kind == "ATTRIBUTE" and name == rule)
        actual = sum(counts[(bucket, rule)] for bucket in ROLES)
        if expected != actual:
            raise SafetyStop("attribute_role_count_mismatch")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_changed")
    return counts


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        counts = audit(args.workbook, args.private_root)
        print("V5_WORKSHEET_ATTRIBUTE_ROLE_AUDIT=COMPLETE")
        for bucket in ROLES:
            for rule in RULES:
                value = counts[(bucket, rule)]
                if value:
                    print("ATTRIBUTE_ROLE_" + bucket + "_" + rule.upper() + "=" + str(value))
        print("ALL_MATCHED_VALUES_REDACTED=YES")
        print("KNOWN_SCHEMA_DOES_NOT_MEAN_PRIVACY_CLEARED=YES")
        print("OPAQUE_VBA_REVIEW_REQUIRED=YES")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("SOURCE_HASH_UNCHANGED=YES")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except Exception as exc:
        # Never output XML values or exception text from untrusted input.
        code = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("V5_WORKSHEET_ATTRIBUTE_ROLE_AUDIT=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
