from __future__ import annotations

import importlib.util
from pathlib import Path

SCRIPT = (
    Path(__file__).resolve().parents[1]
    / "Python"
    / "tools"
    / "audit_private_v5_uid_parent_contexts_readonly.py"
)
SPEC = importlib.util.spec_from_file_location("uid_parent_audit", SCRIPT)
assert SPEC and SPEC.loader
MODULE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(MODULE)

XR = "{http://schemas.microsoft.com/office/spreadsheetml/2014/revision}"
X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
GUID = "{01234567-89AB-CDEF-0123-456789ABCDEF}"


def test_uid_parent_contexts_are_bucketed_without_emitting_names_or_values():
    occurrences = (
        [(X14 + "dataValidation", XR + "uid", GUID)] * 7
        + [(X14 + "ext", XR + "uid", GUID)]
        + [(MAIN + "row", XR + "uid", GUID)] * 5
        + [("{http://schemas.microsoft.com/office/excel/2006/main}other",
            XR + "uid", GUID)] * 8
    )
    result = MODULE.summarize_uid_occurrences(list(occurrences))
    assert result["total"] == 21
    assert result["data_validation"] == 7
    assert result["other_context"] == 14
    assert result["invalid_guid"] == 0
    assert result["duplicate_values"] == 20
    assert result["namespace_counts"]["MSXLSX_04"] == 8
    assert result["namespace_counts"]["SPREADSHEETML_MAIN"] == 5
    assert result["namespace_counts"]["MSXLSX_01"] == 8
    assert result["role_counts"]["DATA_VALIDATION"] == 7
    assert result["role_counts"]["EXTENSION_CONTAINER"] == 1
    assert result["role_counts"]["SPREADSHEETML_ELEMENT"] == 5
    assert result["role_counts"]["MICROSOFT_EXTENSION_ELEMENT"] == 8


def test_uid_parent_audit_rejects_non_revision_attribute():
    occurrences = [("{urn:other}node", "{urn:other}uid", GUID)] * 21
    try:
        MODULE.summarize_uid_occurrences(occurrences)
    except MODULE.SafetyStop as exc:
        assert str(exc) == "unexpected_revision_attribute"
    else:
        raise AssertionError("non-revision uid attribute was accepted")


def test_uid_parent_audit_rejects_unexpected_counts_and_invalid_guid():
    good = [(X14 + "dataValidation", XR + "uid", GUID)] * 7
    good += [(MAIN + "row", XR + "uid", GUID)] * 14
    try:
        MODULE.summarize_uid_occurrences(good[:-1])
    except MODULE.SafetyStop as exc:
        assert str(exc) == "unexpected_uid_total"
    else:
        raise AssertionError("unexpected total was accepted")

    bad = [(X14 + "dataValidation", XR + "uid", GUID)] * 7
    bad += [(MAIN + "row", XR + "uid", "1234567890123456")] * 14
    try:
        MODULE.summarize_uid_occurrences(bad)
    except MODULE.SafetyStop as exc:
        assert str(exc) == "invalid_guid_lexical_value"
    else:
        raise AssertionError("invalid GUID was accepted")


def test_local_audit_is_hash_pinned_read_only_and_redacts_xml_details():
    source = SCRIPT.read_text(encoding="utf-8")
    assert MODULE.EXPECTED_SHA256 in source
    assert 'zipfile.ZipFile(workbook, "r")' in source
    assert "XML_NAMES_PRINTED=NO" in source
    assert "NAMESPACE_URIS_PRINTED=NO" in source
    assert "MATCHED_VALUES_PRINTED=NO" in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "workbook.save" not in source.lower()
    assert "subprocess" not in source
