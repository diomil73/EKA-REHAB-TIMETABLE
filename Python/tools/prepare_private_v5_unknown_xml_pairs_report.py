"""Produce a local-only, redacted reviewer CSV for unresolved V5 XML pairs.

This is NOT a sanitization tool and does NOT clear any patient data. The report
contains XML element and attribute names which may themselves be sensitive:
keep it only inside DIOMIL_PRIVATE, do not paste/upload/distribute the report.
No attribute values, workbook XML, file paths, sheet identities, cell addresses,
raw digests or patient data are written. Output is exclusive-create, no overwrite.
"""
from __future__ import annotations

import argparse
from collections import Counter
import csv
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from tools.classify_private_v5_worksheet_xml_exact_pairs_readonly import (
    EXPECTED_SHA256, PRIVATE_ROOT_NAME, RULES, _DETECTORS,
    BUCKETS, sha, exact_role, audit as prior_audit, SafetyStop,
    _category,
)

REPORT_BASENAME = "DIOMIL_V5_UNRESOLVED_XML_PAIR_REVIEW_PRIVATE.csv"
UNKNOWN = "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _safe_xml_name(name: str) -> str:
    """Retain a safe local-review label without passing arbitrary XML strings."""
    local = _local(name)
    if not local or len(local) > 80 or not local.isascii() or not all(
        c.isalnum() or c in "_-." for c in local
    ):
        return "REDACTED_NONSTANDARD_XML_NAME"
    return local


def unknown_pairs(data: bytes) -> Counter[tuple[str, str, str]]:
    counts: Counter[tuple[str, str, str]] = Counter()
    for element in ET.fromstring(data).iter():
        for attr, value in element.attrib.items():
            if exact_role(element.tag, attr) != UNKNOWN:
                continue
            tag_label = _safe_xml_name(element.tag)
            attr_label = _safe_xml_name(attr)
            for rule, pattern in _DETECTORS.items():
                if pattern.search(value):
                    counts[(tag_label, attr_label, rule)] += 1
    return counts


def produce(source: Path, private_root: Path, output: Path) -> tuple[int, int]:
    root, target = private_root.resolve(), source.resolve()
    if (private_root.is_symlink() or source.is_symlink()
            or root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or target.parent != root or target.suffix.casefold() != ".xlsm"
            or ROOT in target.parents or output.is_symlink()
            or output.resolve().parent != root or output.name != REPORT_BASENAME):
        raise SafetyStop("private_path_rejected")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")
    if output.exists():
        raise SafetyStop("review_report_already_exists")

    old = prior_audit(source, private_root)
    counts: Counter[tuple[str, str, str]] = Counter()
    with zipfile.ZipFile(target) as archive:
        for member in archive.infolist():
            if (_category(member.filename) == "worksheets"
                    and member.filename.casefold().endswith(".xml")):
                counts.update(unknown_pairs(archive.read(member)))

    for rule in RULES:
        expected = old[(UNKNOWN, rule)]
        actual = sum(n for (_, _, name), n in counts.items() if name == rule)
        if expected != actual:
            raise SafetyStop("unresolved_pair_count_mismatch")
    if sha(target) != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_changed")

    # The report deliberately never contains patient content or cell values.
    # Element and attribute *names* remain local-only, and must not be shared.
    with output.open("x", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(("xml_element_name_private", "xml_attribute_name_private",
                         "detector", "matching_field_count", "review_status"))
        for (element, attribute, rule), count in sorted(counts.items()):
            # Excel's built-in name vocabulary is mostly stable; unknown names
            # can still be sensitive, so the file MUST remain in private root.
            writer.writerow((element, attribute, rule, count, "NOT_CLEARED"))
    return len(counts), sum(counts.values())


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--workbook", type=Path, required=True)
    p.add_argument("--private-root", type=Path, required=True)
    args = p.parse_args()
    output = args.private_root / REPORT_BASENAME
    try:
        pairs, fields = produce(args.workbook, args.private_root, output)
        print("PRIVATE_XML_PAIR_REVIEW_REPORT=CREATED")
        print("UNKNOWN_PAIR_GROUPS=" + str(pairs))
        print("UNKNOWN_PAIR_MATCHED_FIELDS=" + str(fields))
        print("REPORT_LOCATION=DIOMIL_PRIVATE_ONLY")
        print("REPORT_MUST_NOT_BE_UPLOADED_OR_PASTED=YES")
        print("REPORT_CONTAINS_NO_MATCHED_ATTRIBUTE_VALUES=YES")
        print("SOURCE_HASH_UNCHANGED=YES")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except Exception as exc:
        # Never print XML names, matched values, the output path or raw errors.
        reason = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("PRIVATE_XML_PAIR_REVIEW_REPORT=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
