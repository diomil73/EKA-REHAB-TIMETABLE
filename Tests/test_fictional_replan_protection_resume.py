"""Protection-only reconstruction must not carry witness worksheet business cells."""
import pytest
from tools.resume_fictional_restore_and_replan_native import protection_only_xml

NS = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PREFIX = b'<worksheet xmlns="' + NS + b'"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
SUFFIX = b'<pageMargins left="1"/></worksheet>'
PROTECTED = b'<sheetProtection sheet="1" objects="1" scenarios="1"/>'


def test_protection_only_does_not_import_witness_cells():
    original = PREFIX + SUFFIX
    witness = PREFIX.replace(b"<v>1</v>", b"<v>999</v>") + PROTECTED + SUFFIX
    assert protection_only_xml(original, witness) == PREFIX + PROTECTED + SUFFIX


def test_protection_only_replaces_disabled_element():
    original = PREFIX + b'<sheetProtection sheet="0"/>' + SUFFIX
    assert protection_only_xml(original, PREFIX + PROTECTED + SUFFIX) == PREFIX + PROTECTED + SUFFIX


@pytest.mark.parametrize("witness_element", [
    b'',
    b'<sheetProtection sheet="0" objects="1" scenarios="1"/>',
    b'<sheetProtection sheet="1" objects="1" scenarios="1" password="DEAD"/>',
    PROTECTED + PROTECTED,
])
def test_protection_only_rejects_ambiguous_or_unprotected_witness(witness_element):
    with pytest.raises(RuntimeError):
        protection_only_xml(PREFIX + SUFFIX, PREFIX + witness_element + SUFFIX)


def test_protection_only_refuses_already_protected_or_unsupported_layout():
    with pytest.raises(RuntimeError, match="already_protected"):
        protection_only_xml(PREFIX + PROTECTED + SUFFIX, PREFIX + PROTECTED + SUFFIX)
    with pytest.raises(RuntimeError, match="unsupported_protection_insertion"):
        protection_only_xml(PREFIX + b'<sheetCalcPr fullCalcOnLoad="1"/>' + SUFFIX,
                            PREFIX + PROTECTED + SUFFIX)
