"""Read-only, value-free XML field-context triage for the private V5 candidate.

Reports the count of flagged XML text/attribute fields grouped by vetted, fixed
context labels (not sheet names, paths, element strings, cell addresses or values).
The strict OPC audit and existing category/rule detector are required to match.
No privacy clearance or operational authorization is possible from this tool.
"""
from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from tools.classify_private_v5_xml_privacy_findings_readonly import (
    CATEGORIES, RULES, EMAIL_PATTERN, PHONE_PATTERN, IDENTIFIER_PATTERN,
    EXPECTED_SHA256, PRIVATE_ROOT_NAME, sha, summarize,
    classify_xml, _category, SafetyStop,
)

CONTEXTS = (
    "CELL_VALUE", "CELL_FORMULA", "CELL_TEXT",
    "CHART_DATA_OR_REFERENCE", "DRAWING_GEOMETRY", "DRAWING_TEXT_OR_PROPERTY",
    "WORKBOOK_METADATA", "OTHER_XML_FIELD",
)
_DETECTORS = {
    "email": EMAIL_PATTERN,
    "phone_like": PHONE_PATTERN,
    "identifier_like": IDENTIFIER_PATTERN,
}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1].casefold()


def context_for(category: str, tag: str, attribute: str | None) -> str:
    """Map private XML fields only to static, pre-approved generic labels."""
    leaf = _local(tag)
    attr = _local(attribute) if attribute is not None else ""
    if category == "worksheets":
        if leaf == "f":
            return "CELL_FORMULA"
        if leaf in ("v", "is"):
            return "CELL_VALUE"
        if leaf in ("t", "text"):
            return "CELL_TEXT"
    if category == "charts":
        return "CHART_DATA_OR_REFERENCE"
    if category == "drawings":
        if leaf in ("off", "ext", "xfrm", "from", "to", "pos", "position") or attr in (
            "x", "y", "cx", "cy", "dx", "dy", "rot", "w", "h",
        ):
            return "DRAWING_GEOMETRY"
        return "DRAWING_TEXT_OR_PROPERTY"
    if category == "names_and_properties":
        return "WORKBOOK_METADATA"
    return "OTHER_XML_FIELD"


def classify_field_contexts(data: bytes, category: str) -> Counter[tuple[str, str]]:
    """One count per detector matched per XML text, tail or attribute value."""
    result: Counter[tuple[str, str]] = Counter()
    root = ET.fromstring(data)
    for element in root.iter():
        fields = (
            (None, element.text or ""),
            (None, element.tail or ""),
            *((key, value) for key, value in element.attrib.items()),
        )
        for attr, value in fields:
            bucket = context_for(category, element.tag, attr)
            for rule, pattern in _DETECTORS.items():
                if pattern.search(value):
                    result[(bucket, rule)] += 1
    return result


def audit(source: Path, private_root: Path) -> tuple[Counter[tuple[str, str, str]], int]:
    root = private_root.resolve()
    target = source.resolve()
    if (private_root.is_symlink() or source.is_symlink()
            or root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or target.parent != root or target.suffix.casefold() != ".xlsm"
            or ROOT in target.parents):
        raise SafetyStop("private_path_rejected")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")

    # Includes ZIP integrity/CRC, XML parsing, OPC relationships, input SHA.
    expected_by_category, original_flagged = summarize(target, private_root)
    actual: Counter[tuple[str, str, str]] = Counter()
    with zipfile.ZipFile(target) as archive:
        for member in archive.infolist():
            if not member.filename.casefold().endswith((".xml", ".rels")):
                continue
            category = _category(member.filename)
            data = archive.read(member)
            for (bucket, rule), count in classify_field_contexts(data, category).items():
                actual[(category, bucket, rule)] += count

    for category in CATEGORIES:
        for rule in RULES:
            value = sum(actual[(category, bucket, rule)] for bucket in CONTEXTS)
            if value != expected_by_category[category][rule]:
                raise SafetyStop("context_breakdown_inconsistent")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_changed")
    return actual, original_flagged


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        counts, old = audit(args.workbook, args.private_root)
        print("V5_XML_FIELD_CONTEXT_AUDIT=COMPLETE")
        print("ORIGINAL_SCANNER_FLAGGED_FIELDS=" + str(old))
        for category in CATEGORIES:
            for context in CONTEXTS:
                for rule in RULES:
                    value = counts[(category, context, rule)]
                    if value:
                        print("CONTEXT_" + category.upper() + "_" + context + "_" + rule.upper() + "=" + str(value))
        print("UNCLASSIFIED_VALUES_REMAIN_POSSIBLE=YES")
        print("OPAQUE_VBA_BINARY_REVIEW_REQUIRED=YES")
        print("SOURCE_HASH_UNCHANGED=YES")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except Exception as exc:
        # Never output real matched values, custom XML tags, file names or paths.
        code = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("V5_XML_FIELD_CONTEXT_AUDIT=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
