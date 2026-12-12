"""Read-only, value-free audit of exact worksheet XML element/attribute pairs.

The earlier OTHER_KNOWN_SCHEMA classification accepted arbitrary attributes on
known XML elements. This tool deliberately does not. It separates *exact*
standard attribute roles from unfamiliar pairs, and maintains privacy NO.
Never prints raw values, XML names, paths, sheet identities or cell coordinates.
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

from tools.classify_private_v5_worksheet_xml_attribute_roles_readonly import (
    EXPECTED_SHA256, PRIVATE_ROOT_NAME, RULES, _DETECTORS, sha,
    audit as previous_audit, SafetyStop, _local, _category,
)

BUCKETS = (
    "STANDARD_PROTECTION_HASH_OR_FLAGS",
    "STANDARD_VALIDATION_SETTINGS",
    "STANDARD_WORKSHEET_OPTIONS",
    "STANDARD_SELECTION_AND_VIEW",
    "STANDARD_PRINT_OR_PAGE",
    "STANDARD_RANGE_OR_REFERENCE",
    "STANDARD_LAYOUT_OR_GEOMETRY",
    "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW",
)

# Only explicit OOXML element + attribute pairs, not all attributes on a known
# element. A recognized role is NOT a privacy clearance.
PROTECTION = {
    ("sheetprotection", name) for name in (
        "password", "algorithmname", "hashvalue", "saltvalue", "spincount",
        "sheet", "objects", "scenarios", "formatcells", "formatcolumns",
        "formatrows", "insertcolumns", "insertrows", "insertHyperlinks".casefold(),
        "deletecolumns", "deleterows", "selectlockedcells",
        "selectunlockedcells", "sort", "autofilter", "pivottables",
    )
}
VALIDATION = {
    ("datavalidation", name) for name in (
        "type", "errorstyle", "imeMode".casefold(), "operator",
        "allowblank", "showdropDown".casefold(), "showinputmessage",
        "showerrormessage", "sqref", "errortitle", "error",
        "prompttitle", "prompt",
    )
}
WORKSHEET = {
    ("worksheet", name) for name in ("conformance", "ignorable")
} | {
    ("sheetpr", name) for name in ("codeName".casefold(), "filtermode", "published", "syncHorizontal".casefold(), "syncvertical")
} | {
    ("sheetformatpr", name) for name in ("basecolwidth", "defaultcolwidth", "defaultrowheight", "customheight", "zeroheight")
}
VIEWS = {
    ("sheetview", name) for name in (
        "windowprotection", "showformulas", "showgridlines", "showrowcolheaders",
        "showzeros", "righttoleft", "tabselected", "showruler", "showoutlineSymbols".casefold(),
        "defaultgridcolor", "zoomscale", "zoomscalenormal", "zoomscalesheetlayoutview",
        "zoomscalepagelayoutview", "workbookviewid", "topleftcell",
    )
} | {
    ("selection", name) for name in ("pane", "activecell", "activecellid", "sqref")
} | {
    ("pane", name) for name in ("xsplit", "ysplit", "topleftcell", "activepane", "state")
}
PRINT = {
    ("pagesetup", name) for name in (
        "papersize", "scale", "firstpagenumber", "fittowidth", "fittoheight",
        "pageorder", "orientation", "useprinterdefaults", "blackandwhite",
        "draft", "cellcomments", "usefirstpagenumber", "errors", "horizontalDpi".casefold(),
        "verticalDpi".casefold(), "copies", "id",
    )
} | {
    ("pagemargins", name) for name in ("left", "right", "top", "bottom", "header", "footer")
} | {
    ("printoptions", name) for name in ("horizontalcentered", "verticalcentered", "headings", "gridlines", "gridlinesset")
}
REF = {
    ("dimension", "ref"), ("mergecell", "ref"), ("autofilter", "ref"),
    ("conditionalformatting", "sqref"), ("hyperlink", "ref"),
    ("tablepart", "id"), ("drawing", "id"), ("legacydrawing", "id"),
}
LAYOUT = {
    ("row", name) for name in ("r", "spans", "s", "customformat", "ht", "hidden", "customheight", "outlinelevel", "collapsed", "thicktop", "thickbot")
} | {
    ("col", name) for name in ("min", "max", "width", "style", "hidden", "bestfit", "customwidth", "phonetic", "outlinelevel", "collapsed")
}


def exact_role(element: str, attribute: str) -> str:
    pair = (_local(element), _local(attribute))
    if pair in PROTECTION: return "STANDARD_PROTECTION_HASH_OR_FLAGS"
    if pair in VALIDATION: return "STANDARD_VALIDATION_SETTINGS"
    if pair in WORKSHEET: return "STANDARD_WORKSHEET_OPTIONS"
    if pair in VIEWS: return "STANDARD_SELECTION_AND_VIEW"
    if pair in PRINT: return "STANDARD_PRINT_OR_PAGE"
    if pair in REF: return "STANDARD_RANGE_OR_REFERENCE"
    if pair in LAYOUT: return "STANDARD_LAYOUT_OR_GEOMETRY"
    return "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW"


def classify(data: bytes) -> Counter[tuple[str, str]]:
    counts: Counter[tuple[str, str]] = Counter()
    for element in ET.fromstring(data).iter():
        for attribute, value in element.attrib.items():
            bucket = exact_role(element.tag, attribute)
            for name, regex in _DETECTORS.items():
                if regex.search(value):
                    counts[(bucket, name)] += 1
    return counts


def audit(source: Path, private_root: Path) -> Counter[tuple[str, str]]:
    root, target = private_root.resolve(), source.resolve()
    if (private_root.is_symlink() or source.is_symlink() or not root.is_dir()
            or root.name != PRIVATE_ROOT_NAME or target.parent != root
            or target.suffix.casefold() != ".xlsm" or ROOT in target.parents):
        raise SafetyStop("private_path_rejected")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")
    old = previous_audit(source, private_root)
    counts: Counter[tuple[str, str]] = Counter()
    with zipfile.ZipFile(target) as archive:
        for member in archive.infolist():
            if (_category(member.filename) == "worksheets"
                    and member.filename.casefold().endswith(".xml")):
                counts.update(classify(archive.read(member)))
    for rule in RULES:
        expected = sum(old[(bucket, rule)] for bucket in (
            "RANGE_REFERENCE", "LAYOUT_GEOMETRY", "PRINT_OR_VIEW_SETTING",
            "PROTECTION_OR_VALIDATION", "DRAWING_OR_RELATIONSHIP_REFERENCE",
            "STYLE_OR_FORMATTING", "OTHER_KNOWN_SCHEMA", "UNKNOWN_REVIEW",
        ))
        actual = sum(counts[(bucket, rule)] for bucket in BUCKETS)
        if expected != actual:
            raise SafetyStop("exact_pair_count_mismatch")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_changed")
    return counts


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--workbook", type=Path, required=True)
    p.add_argument("--private-root", type=Path, required=True)
    args = p.parse_args()
    try:
        counts = audit(args.workbook, args.private_root)
        print("V5_EXACT_XML_PAIR_AUDIT=COMPLETE")
        for bucket in BUCKETS:
            for rule in RULES:
                if counts[(bucket, rule)]:
                    print("EXACT_ROLE_" + bucket + "_" + rule.upper() + "=" + str(counts[(bucket, rule)]))
        print("KNOWN_PAIR_IS_NOT_PRIVACY_CLEARANCE=YES")
        print("UNKNOWN_PAIRS_REQUIRE_PRIVATE_REVIEW=YES")
        print("OPAQUE_VBA_REVIEW_REQUIRED=YES")
        print("SOURCE_HASH_UNCHANGED=YES")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except Exception as exc:
        print("V5_EXACT_XML_PAIR_AUDIT=SAFETY_STOP")
        print("REASON_CODE=" + (str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__))
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
