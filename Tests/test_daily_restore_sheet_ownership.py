import pytest

from rehab_excel.daily_restore_sheet_ownership import (
    RESTORE_SHEET_NAMES,
    RESTORE_SHEET_OWNERSHIP,
    get_restore_sheet_ownership,
    restore_sheet_write_authorized,
)


def test_inventory_contains_exactly_the_five_restore_sheets():
    assert RESTORE_SHEET_NAMES == (
        "DAILY_REPLACEMENT_FACTS",
        "DAILY_CHANGE_LEDGER",
        "THERAPIST_DAILY",
        "MASTER_SCHEDULE",
        "DAILY_STATISTICS",
    )


@pytest.mark.parametrize("sheet_name", RESTORE_SHEET_NAMES)
def test_every_restore_sheet_remains_fail_closed_until_native_acceptance(sheet_name):
    contract = get_restore_sheet_ownership(sheet_name)
    assert contract.write_status.startswith("BLOCKED_")
    assert restore_sheet_write_authorized(sheet_name) is False
    assert contract.evidence_required


def test_daily_replacement_facts_does_not_confuse_status_column_with_whole_sheet_ownership():
    contract = get_restore_sheet_ownership("DAILY_REPLACEMENT_FACTS")
    assert contract.schema_status == "HEADERS_A_J_KNOWN"
    assert "restore-mutated Status column J only" in contract.evidence_required
    assert "this does not authorize copying the A:J rectangle" in contract.notes


def test_ledger_contract_keeps_both_schema_mappings_and_display_row_sentinels():
    contract = get_restore_sheet_ownership("DAILY_CHANGE_LEDGER")
    assert contract.schema_status == "DUAL_SCHEMA_A_L_OR_A_S"
    assert "modern Status/RestoredAt J/K mapping" in contract.evidence_required
    assert "legacy Status/RestoredAt L/Q mapping" in contract.evidence_required
    assert "DisplayRow L/S preservation" in contract.evidence_required
    assert "VBA module parity with the Python mapping" in contract.evidence_required


def test_therapist_daily_contract_requires_dynamic_panel_and_controls():
    contract = get_restore_sheet_ownership("THERAPIST_DAILY")
    assert "daily-change panel exact anchor and extent" in contract.evidence_required
    assert "FormControls/shapes inventory and OnAction preservation" in contract.evidence_required


def test_master_contract_requires_both_schemas_and_out_of_schema_sentinels():
    contract = get_restore_sheet_ownership("MASTER_SCHEDULE")
    assert "11- and 13-column exact header/schema dispatch" in contract.evidence_required
    assert "toolbar/header/out-of-schema sentinel preservation" in contract.evidence_required


def test_statistics_contract_is_limited_to_report_columns_a_to_c():
    contract = get_restore_sheet_ownership("DAILY_STATISTICS")
    assert "A:C-only generated report boundary" in contract.evidence_required
    assert "D onward sentinel preservation" in contract.evidence_required


def test_unknown_sheet_is_rejected_closed():
    with pytest.raises(KeyError, match="Unknown Restore sheet"):
        get_restore_sheet_ownership("PATIENTS")


def test_all_isolated_native_probes_are_recorded_green_without_authorizing_integrated_writes():
    for contract in RESTORE_SHEET_OWNERSHIP:
        assert contract.schema_status.startswith("NATIVE_GREEN")
        assert contract.write_status.startswith("BLOCKED_")
        assert "integrated" in contract.notes.casefold() or contract.sheet_name == "DAILY_CHANGE_LEDGER"
