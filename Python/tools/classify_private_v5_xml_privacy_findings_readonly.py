"""Redacted, read-only category/rule breakdown of private V5 XLSM XML findings.

Uses the validated deep-package inventory as a prerequisite. Reports only
aggregate category and detector counts, never strings, XPath, sheet names,
cell references, source paths or VBA/COM data. No claim of privacy acceptance.
"""
from __future__ import annotations

import argparse
from collections import Counter
import hashlib
from pathlib import Path
import sys
import zipfile
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from tools.inspect_h10_v5_deep_package_readonly import (
    CATEGORIES, EMAIL_PATTERN, PHONE_PATTERN, IDENTIFIER_PATTERN,
    SafetyStop, _category, inspect,
)

EXPECTED_SHA256 = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
RULES = ("email", "phone_like", "identifier_like")
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"


def sha(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def classify_xml(data: bytes) -> Counter[str]:
    """Count detector hits by candidate XML text/attribute field.

    A field matching more than one rule increments each corresponding rule.
    This *does not* count matching substrings or patients and cannot prove PII.
    """
    result: Counter[str] = Counter({name: 0 for name in RULES})
    root = ET.fromstring(data)
    for element in root.iter():
        for value in (element.text or "", element.tail or "", *element.attrib.values()):
            if EMAIL_PATTERN.search(value):
                result["email"] += 1
            if PHONE_PATTERN.search(value):
                result["phone_like"] += 1
            if IDENTIFIER_PATTERN.search(value):
                result["identifier_like"] += 1
    return result


def summarize(path: Path, private_root: Path) -> tuple[dict[str, Counter[str]], int]:
    if (private_root.is_symlink() or private_root.resolve().name != PRIVATE_ROOT_NAME
            or path.is_symlink() or path.resolve().parent != private_root.resolve()):
        raise SafetyStop("private_path_rejected")
    if sha(path) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")
    # Reuse all existing ZIP member, schema, CRC, OPC relationship and
    # read-only checks rather than inventing a weaker package validator.
    _, _, _, _, old_total = inspect(path, private_root=private_root)
    counts = {category: Counter({rule: 0 for rule in RULES}) for category in CATEGORIES}
    with zipfile.ZipFile(path, "r") as archive:
        for info in archive.infolist():
            if not info.filename.casefold().endswith((".xml", ".rels")):
                continue
            category = _category(info.filename)
            counts[category].update(classify_xml(archive.read(info)))
    # The existing scan counts fields once when ANY detector matches.
    # This classifier counts each detector separately, so category/rule sum
    # may exceed the old total where detectors overlap.
    if sum(counts[cat][rule] for cat in CATEGORIES for rule in RULES) < old_total:
        raise SafetyStop("privacy_breakdown_inconsistent")
    if sha(path) != EXPECTED_SHA256:
        raise SafetyStop("candidate_changed_during_audit")
    return counts, old_total


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        counts, old_total = summarize(args.workbook, args.private_root)
        print("V5_XML_PRIVACY_BREAKDOWN=COMPLETE")
        print(f"ORIGINAL_SCANNER_FLAGGED_FIELDS={old_total}")
        for category in CATEGORIES:
            values = counts[category]
            print(f"CATEGORY_{category.upper()}_EMAIL={values['email']}")
            print(f"CATEGORY_{category.upper()}_PHONE_LIKE={values['phone_like']}")
            print(f"CATEGORY_{category.upper()}_IDENTIFIER_LIKE={values['identifier_like']}")
        print("OPAQUE_VBA_AND_OTHER_BINARY_REVIEW=REQUIRED")
        print("CANDIDATE_SHA256_UNCHANGED=YES")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except Exception as exc:
        # Never log exception strings, workbook contents, XML paths or user values.
        code = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("V5_XML_PRIVACY_BREAKDOWN=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
