"""Read-only, value-redacted parent-context audit for the 21 V5 revision UIDs.

Reads only the hash-pinned private XLSM package's worksheet XML. It does not
launch Excel, inspect cells as business data, save a workbook, or execute VBA.
It reports fixed namespace/element-role buckets only; no XML names, URIs,
part paths, attribute values, or patient content are printed.
All findings remain NOT_CLEARED. This is a structural triage, not privacy
acceptance or proof that every context is permitted by MS-XLSX.
"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

EXPECTED_SHA256 = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"
WORKBOOK_BASENAME = "DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm"
EXPECTED_WORKSHEETS = 25
EXPECTED_UIDS = 21
EXPECTED_DATA_VALIDATION = 7
EXPECTED_OTHER_CONTEXT = 14

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
REVISION_NS = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
GUID = re.compile(r"^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$")

APPENDIX_NAMESPACES = {
    "MSXLSX_01": "http://schemas.microsoft.com/office/excel/2006/main",
    "MSXLSX_02": "http://schemas.microsoft.com/office/drawing/2010/slicer",
    "MSXLSX_03": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    "MSXLSX_04": X14_NS,
    "MSXLSX_05": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "MSXLSX_06": "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac",
    "MSXLSX_07": "http://schemas.microsoft.com/office/drawing/2012/timeslicer",
    "MSXLSX_08": "http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing",
    "MSXLSX_09": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac",
    "MSXLSX_10": "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main",
    "MSXLSX_11": "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main",
    "MSXLSX_12": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10",
    "MSXLSX_13": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision9",
    "MSXLSX_14": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6",
    "MSXLSX_15": REVISION_NS,
    "MSXLSX_16": "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
    "MSXLSX_17": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
    "MSXLSX_18": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision5",
    "MSXLSX_19": "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout",
    "MSXLSX_20": "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2",
    "MSXLSX_21": "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata",
    "MSXLSX_22": "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures",
    "MSXLSX_23": "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
    "MSXLSX_24": "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main",
    "MSXLSX_25": "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray",
    "MSXLSX_26": "http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews",
    "MSXLSX_27": "http://schemas.microsoft.com/office/spreadsheetml/2019/extlinksprops",
    "MSXLSX_28": "http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage",
    "MSXLSX_29": "http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020",
    "MSXLSX_30": "http://schemas.microsoft.com/office/spreadsheetml/2020/threadedcomments2",
    "MSXLSX_31": "http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh",
    "MSXLSX_32": "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo",
    "MSXLSX_33": "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData",
    "MSXLSX_34": "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021",
    "MSXLSX_35": "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel",
    "MSXLSX_36": "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag",
    "MSXLSX_37": "http://schemas.microsoft.com/office/spreadsheetml/2023/msForms",
    "MSXLSX_38": "http://schemas.microsoft.com/office/spreadsheetml/2023/externalCodeService",
    "MSXLSX_39": "http://schemas.microsoft.com/office/spreadsheetml/2023/python",
    "MSXLSX_40": "http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation",
    "MSXLSX_41": "http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh",
    "MSXLSX_42": "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion",
    "MSXLSX_43": "http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons",
    "MSXLSX_44": "http://schemas.microsoft.com/office/spreadsheetml/2025/externalCodeService2",
    "MSXLSX_45": "http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource",
}
NAMESPACE_CODES = {uri: code for code, uri in APPENDIX_NAMESPACES.items()}


class SafetyStop(RuntimeError):
    pass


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
    if namespace in NAMESPACE_CODES:
        return NAMESPACE_CODES[namespace]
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


def summarize_uid_occurrences(occurrences: list[tuple[str, str, str]]) -> dict[str, object]:
    namespace_counts: Counter[str] = Counter()
    role_counts: Counter[str] = Counter()
    context_keys: set[tuple[str, str]] = set()
    invalid_guid = 0
    values: set[str] = set()
    duplicate_values = 0
    data_validation = 0

    for parent_tag, attribute_tag, value in occurrences:
        attr_namespace, attr_local = _split_qname(attribute_tag)
        if attr_namespace != REVISION_NS or attr_local != "uid":
            raise SafetyStop("unexpected_revision_attribute")
        parent_namespace, parent_local = _split_qname(parent_tag)
        namespace_counts[parent_namespace_bucket(parent_namespace)] += 1
        role_counts[parent_element_role(parent_namespace, parent_local)] += 1
        context_keys.add((parent_namespace, parent_local))
        if parent_namespace == X14_NS and parent_local == "dataValidation":
            data_validation += 1
        if not GUID.fullmatch(value):
            invalid_guid += 1
        if value in values:
            duplicate_values += 1
        values.add(value)

    total = len(occurrences)
    if total != EXPECTED_UIDS:
        raise SafetyStop("unexpected_uid_total")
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
        "unique_values": len(values),
        "duplicate_values": duplicate_values,
        "namespace_counts": namespace_counts,
        "role_counts": role_counts,
        "context_groups": len(context_keys),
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

    occurrences: list[tuple[str, str, str]] = []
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
                    for attribute_name, value in element.attrib.items():
                        namespace, local = _split_qname(attribute_name)
                        if namespace == REVISION_NS and local == "uid":
                            occurrences.append((element.tag, attribute_name, value))
    except (OSError, zipfile.BadZipFile, ET.ParseError) as exc:
        raise SafetyStop("workbook_package_read_failed") from exc

    result = summarize_uid_occurrences(occurrences)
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
    workbook = args.private_root / WORKBOOK_BASENAME
    try:
        result = audit_workbook(workbook, args.private_root)
        print("V5_UID_PARENT_CONTEXT_AUDIT=COMPLETE")
        print(f"WORKSHEET_PARTS_READONLY={EXPECTED_WORKSHEETS}")
        print(f"MSXLSX15_UID_ATTRIBUTE_MATCHES={result['total']}")
        print(f"MSXLSX15_UID_ON_CT_DATAVALIDATION={result['data_validation']}")
        print(f"MSXLSX15_UID_ON_OTHER_CONTEXT={result['other_context']}")
        print(f"UID_PARENT_ELEMENT_CONTEXT_GROUPS={result['context_groups']}")
        for key in sorted(result["namespace_counts"]):
            print(f"UID_PARENT_NAMESPACE_{key}={result['namespace_counts'][key]}")
        for key in sorted(result["role_counts"]):
            print(f"UID_PARENT_ROLE_{key}={result['role_counts'][key]}")
        print(f"UID_ST_GUID_LEXICAL_INVALID={result['invalid_guid']}")
        print(f"UID_VALUES_UNIQUE={ 'YES' if result['duplicate_values'] == 0 else 'NO' }")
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
    except (SafetyStop, OSError, UnicodeError) as exc:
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
