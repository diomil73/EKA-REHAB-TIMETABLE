"""Read-only, value-redacted parent-context audit of the 21 reviewed XML findings.

Unlike a whole-workbook UID count, this reconciles only the exact four detector
groups in the existing private reviewer CSV. The previous audit's 21 count
was scoped to those detector-matched fields, not every xr:uid in every part.
No XML names, URIs, paths, attribute values, or patient content are printed.
All findings remain NOT_CLEARED; no privacy or operational acceptance.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from tools.review_private_v5_unknown_xml_pairs_local import load_report, SafetyStop
from tools.classify_private_v5_worksheet_xml_exact_pairs_readonly import exact_role
from tools.classify_private_v5_worksheet_xml_attribute_roles_readonly import _DETECTORS

EXPECTED_SHA256 = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"
WORKBOOK_BASENAME = "DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm"
REPORT_BASENAME = "DIOMIL_V5_UNRESOLVED_XML_PAIR_REVIEW_PRIVATE.csv"
DECISIONS_BASENAME = "DIOMIL_V5_XML_PAIR_REVIEW_DECISIONS_PRIVATE.csv"
EXPECTED_WORKSHEETS = 25
EXPECTED_MATCHES = 21
EXPECTED_DATA_VALIDATION = 7
EXPECTED_OTHER_CONTEXT = 14

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
REVISION_NS = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
GUID = re.compile(r"^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$")


def _split_qname(name: str) -> tuple[str, str]:
    if name.startswith("{") and "}" in name:
        namespace, local = name[1:].split("}", 1)
        return namespace, local
    return "", name


def parent_namespace_bucket(namespace: str) -> str:
    if not namespace:
        return "EMPTY"
    if namespace == MAIN_NS:
        return "SPREADSHEETML_MAIN"
    if namespace == X14_NS:
        return "MSXLSX_04"
    if namespace.startswith("http://schemas.microsoft.com/office/"):
        return "MICROSOFT_OTHER"
    if namespace.startswith("http://schemas.openxmlformats.org/"):
        return "OPENXML_OTHER"
    return "OTHER"


def parent_element_role(namespace: str, local_name: str) -> str:
    if namespace == X14_NS and local_name == "dataValidation":
        return "DATA_VALIDATION"
    if local_name in {"ext", "extLst"}:
        return "EXTENSION_CONTAINER"
    if namespace == MAIN_NS:
        return "SPREADSHEETML_ELEMENT"
    if namespace.startswith("http://schemas.microsoft.com/office/"):
        return "MICROSOFT_EXTENSION_ELEMENT"
    if namespace.startswith("http://schemas.openxmlformats.org/"):
        return "OPENXML_ELEMENT"
    return "OTHER_ELEMENT"


def _validated_decision_rows(private_root: Path, report_rows: list[dict[str, str]]) -> None:
    path = private_root / DECISIONS_BASENAME
    if path.is_symlink() or not path.is_file() or path.stat().st_size > 64_000:
        raise SafetyStop("invalid_private_decisions")
    expected = {
        (r["xml_element_name_private"], r["xml_attribute_name_private"],
         r["detector"], r["matching_field_count"])
        for r in report_rows
    }
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        required = (
            "xml_element_name_private", "xml_attribute_name_private", "detector",
            "matching_field_count", "review_status",
            "local_reviewer_classification", "clearance",
        )
        if tuple(reader.fieldnames or ()) != required:
            raise SafetyStop("unexpected_private_decision_schema")
        rows = list(reader)
    if len(rows) != 4:
        raise SafetyStop("unexpected_private_decision_count")
    actual = set()
    for row in rows:
        if (row["review_status"] != "NOT_CLEARED"
                or row["local_reviewer_classification"] != "UNKNOWN_REQUIRES_REVIEW"
                or row["clearance"] != "NOT_CLEARED"):
            raise SafetyStop("unexpected_human_review_state")
        actual.add((row["xml_element_name_private"], row["xml_attribute_name_private"],
                    row["detector"], row["matching_field_count"]))
    if actual != expected:
        raise SafetyStop("private_decision_report_mismatch")


def _expected_groups(rows: list[dict[str, str]]) -> dict[tuple[str, str, str], int]:
    groups: dict[tuple[str, str, str], int] = {}
    for row in rows:
        key = (row["xml_element_name_private"].casefold(),
               row["xml_attribute_name_private"].casefold(), row["detector"])
        if key in groups:
            raise SafetyStop("duplicate_private_group")
        try:
            groups[key] = int(row["matching_field_count"])
        except (ValueError, TypeError):
            raise SafetyStop("invalid_private_group_count") from None
    if len(groups) != 4 or sum(groups.values()) != EXPECTED_MATCHES:
        raise SafetyStop("private_group_reconciliation_failed")
    return groups


def summarize_flagged_occurrences(
    occurrences: list[tuple[str, str, str, str]],
    expected_groups: dict[tuple[str, str, str], int],
) -> dict[str, object]:
    observed: Counter[tuple[str, str, str]] = Counter()
    namespace_counts: Counter[str] = Counter()
    role_counts: Counter[str] = Counter()
    contexts: set[tuple[str, str]] = set()
    invalid_guid = 0
    values: set[str] = set()
    duplicate_values = 0
    data_validation = 0

    for parent_tag, attribute_tag, detector, value in occurrences:
        parent_namespace, parent_local = _split_qname(parent_tag)
        attr_namespace, attr_local = _split_qname(attribute_tag)
        if attr_namespace != REVISION_NS or attr_local != "uid":
            raise SafetyStop("flagged_field_not_revision_uid")
        key = (parent_local.casefold(), attr_local.casefold(), detector)
        if key not in expected_groups:
            raise SafetyStop("unexpected_flagged_group")
        observed[key] += 1
        namespace_counts[parent_namespace_bucket(parent_namespace)] += 1
        role_counts[parent_element_role(parent_namespace, parent_local)] += 1
        contexts.add((parent_namespace, parent_local))
        if parent_namespace == X14_NS and parent_local == "dataValidation":
            data_validation += 1
        if not GUID.fullmatch(value):
            invalid_guid += 1
        if value in values:
            duplicate_values += 1
        values.add(value)

    if observed != Counter(expected_groups):
        raise SafetyStop("private_group_observation_mismatch")
    total = sum(observed.values())
    if total != EXPECTED_MATCHES:
        raise SafetyStop("expected_21_matches")
    if data_validation != EXPECTED_DATA_VALIDATION:
        raise SafetyStop("unexpected_data_validation_uid_count")
    if total - data_validation != EXPECTED_OTHER_CONTEXT:
        raise SafetyStop("unexpected_other_context_uid_count")
    if invalid_guid:
        raise SafetyStop("invalid_guid_lexical_value")

    return {
        "total": total,
        "data_validation": data_validation,
        "other_context": total - data_validation,
        "invalid_guid": invalid_guid,
        "duplicate_values": duplicate_values,
        "namespace_counts": namespace_counts,
        "role_counts": role_counts,
        "context_groups": len(contexts),
    }


def audit_workbook(workbook: Path, private_root: Path) -> dict[str, object]:
    if (private_root.is_symlink() or workbook.is_symlink()
            or private_root.resolve().name != PRIVATE_ROOT_NAME
            or not private_root.is_dir()
            or workbook.name != WORKBOOK_BASENAME
            or workbook.resolve().parent != private_root.resolve()
            or not workbook.is_file()):
        raise SafetyStop("private_path_rejected")

    before = hashlib.sha256(workbook.read_bytes()).hexdigest()
    if before != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_mismatch")

    report_rows = load_report(private_root)
    _validated_decision_rows(private_root, report_rows)
    expected_groups = _expected_groups(report_rows)

    occurrences: list[tuple[str, str, str, str]] = []
    worksheet_count = 0
    total_uncompressed = 0
    try:
        with zipfile.ZipFile(workbook, "r") as archive:
            members = [
                item for item in archive.infolist()
                if re.fullmatch(r"xl/worksheets/[^/]+\.xml", item.filename)
            ]
            if len(members) != EXPECTED_WORKSHEETS:
                raise SafetyStop("unexpected_worksheet_part_count")
            for item in members:
                if item.file_size > 8_000_000:
                    raise SafetyStop("worksheet_part_too_large")
                total_uncompressed += item.file_size
                if total_uncompressed > 80_000_000:
                    raise SafetyStop("worksheet_package_limit_exceeded")
                raw = archive.read(item)
                if b"<!DOCTYPE" in raw.upper() or b"<!ENTITY" in raw.upper():
                    raise SafetyStop("xml_dtd_or_entity_rejected")
                root = ET.fromstring(raw)
                worksheet_count += 1
                for element in root.iter():
                    if exact_role(element.tag, "") != "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW":
                        # exact_role expects a pair; attribute checks below are authoritative.
                        pass
                    for attribute_name, value in element.attrib.items():
                        parent_local = _split_qname(element.tag)[1].casefold()
                        attribute_local = _split_qname(attribute_name)[1].casefold()
                        for detector, pattern in _DETECTORS.items():
                            key = (parent_local, attribute_local, detector)
                            if key not in expected_groups:
                                continue
                            if not pattern.search(value):
                                continue
                            occurrences.append((element.tag, attribute_name, detector, value))
    except (OSError, zipfile.BadZipFile, ET.ParseError) as exc:
        raise SafetyStop("workbook_package_read_failed") from exc

    result = summarize_flagged_occurrences(occurrences, expected_groups)
    if worksheet_count != EXPECTED_WORKSHEETS:
        raise SafetyStop("worksheet_count_reconciliation_failed")
    after = hashlib.sha256(workbook.read_bytes()).hexdigest()
    if after != before or after != EXPECTED_SHA256:
        raise SafetyStop("candidate_hash_changed")
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        workbook = args.private_root / WORKBOOK_BASENAME
        result = audit_workbook(workbook, args.private_root)
        print("V5_UID_PARENT_CONTEXT_AUDIT=COMPLETE")
        print(f"WORKSHEET_PARTS_READONLY={EXPECTED_WORKSHEETS}")
        print(f"REVIEWED_PRIVATE_GROUPS=4")
        print(f"REVIEWED_FLAGGED_FIELDS={result['total']}")
        print(f"MSXLSX15_UID_ON_CT_DATAVALIDATION={result['data_validation']}")
        print(f"MSXLSX15_UID_ON_OTHER_CONTEXT={result['other_context']}")
        print(f"UID_PARENT_ELEMENT_CONTEXT_GROUPS={result['context_groups']}")
        for key in sorted(result["namespace_counts"]):
            print(f"UID_PARENT_NAMESPACE_{key}={result['namespace_counts'][key]}")
        for key in sorted(result["role_counts"]):
            print(f"UID_PARENT_ROLE_{key}={result['role_counts'][key]}")
        print(f"UID_ST_GUID_LEXICAL_INVALID={result['invalid_guid']}")
        print(f"UID_VALUES_UNIQUE={'YES' if result['duplicate_values'] == 0 else 'NO'}")
        print("ALL_FINDINGS_REMAIN_NOT_CLEARED=YES")
        print("XML_NAMES_PRINTED=NO")
        print("NAMESPACE_URIS_PRINTED=NO")
        print("MATCHED_VALUES_PRINTED=NO")
        print("WORKBOOK_OPENED=NO")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("SOURCE_HASH_UNCHANGED=YES")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except (SafetyStop, OSError, UnicodeError, csv.Error) as exc:
        reason = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("V5_UID_PARENT_CONTEXT_AUDIT=SAFETY_STOP")
        print(f"REASON_CODE={reason}")
        print("WORKBOOK_OPENED=NO")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
