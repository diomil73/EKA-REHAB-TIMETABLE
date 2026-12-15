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
def test_every_restore_sheet_remains_fail_closed_after_synthetic_native_success(sheet_name):
    contract = get_restore_sheet_ownership(sheet_name)
    assert contract.write_status == "BLOCKED_PENDING_PRIVATE_INTEGRATION_AND_OPERATIONAL_ACCEPTANCE"
    assert restore_sheet_write_authorized(sheet_name) is False
    assert contract.evidence_required


def test_daily_replacement_facts_adapter_scope_is_selected_status_only():
    contract = get_restore_sheet_ownership("DAILY_REPLACEMENT_FACTS")
    assert contract.schema_status == "NATIVE_GREEN_A_J"
    assert "write only J/Status for selected unique ReplacementId rows" in contract.evidence_required
    assert "adapter is implemented and wired" in contract.notes
    assert "synthetic native transaction/rollback GREEN (2026-12-14)" in contract.notes
    assert "operational acceptance pending" in contract.notes


def test_ledger_contract_keeps_both_schema_mappings_and_modern_bridge_gate():
    contract = get_restore_sheet_ownership("DAILY_CHANGE_LEDGER")
    assert contract.schema_status.startswith("NATIVE_GREEN_DUAL_SCHEMA_A_L_OR_A_S")
    assert "embedded VBA marker must match detected schema (MODERN_A_L / LEGACY_A_S)" in contract.evidence_required
    assert "write only mapped Status/RestoredAt columns; preserve DisplayRow L/S" in contract.evidence_required
    assert "modern A:L in-session bridge module must match exact transformed source in preview and target" in contract.evidence_required
    assert "currently requires MODERN_A_L" in contract.notes


def test_therapist_daily_contract_requires_preview_binding_and_dynamic_panel_controls():
    contract = get_restore_sheet_ownership("THERAPIST_DAILY")
    assert "verify patch values and presentation against the open preview workbook" in contract.evidence_required
    assert "resolve and snapshot the daily-change panel anchor and dynamic extent" in contract.evidence_required
    assert "snapshot/restore shapes, FormControls and exact OnAction values" in contract.evidence_required
    assert "transformed bridge" in contract.notes


def test_master_contract_requires_both_schemas_and_planner_identity():
    contract = get_restore_sheet_ownership("MASTER_SCHEDULE")
    assert "revalidate exact 11- or 13-column schema and formula-template row" in contract.evidence_required
    assert "validate PATIENT_PLANNER PatientID identity for every projected row" in contract.evidence_required
    assert "preserve toolbar/header and out-of-schema N/P sentinels" in contract.evidence_required


def test_statistics_contract_is_limited_to_report_columns_a_to_c():
    contract = get_restore_sheet_ownership("DAILY_STATISTICS")
    assert "retain report-title identity guard and bounded A:C-only rebuild" in contract.evidence_required
    assert "preserve D onward values, formulas, formats and shapes" in contract.evidence_required
    assert "synthetic integrated five-adapter native rollback GREEN (2026-12-14)" in contract.notes
    assert "operational acceptance pending" in contract.notes


def test_all_five_ownership_notes_reconcile_completed_synthetic_native_gate():
    for contract in RESTORE_SHEET_OWNERSHIP:
        assert "2026-12-14" in contract.notes
        assert "GREEN" in contract.notes
        assert "operational acceptance pending" in contract.notes
        assert contract.write_status == (
            "BLOCKED_PENDING_PRIVATE_INTEGRATION_AND_OPERATIONAL_ACCEPTANCE"
        )
        assert restore_sheet_write_authorized(contract.sheet_name) is False


def test_unknown_sheet_is_rejected_closed():
    with pytest.raises(KeyError, match="Unknown Restore sheet"):
        get_restore_sheet_ownership("PATIENTS")


def test_all_isolated_native_probes_are_recorded_green_without_authorizing_integrated_writes():
    for contract in RESTORE_SHEET_OWNERSHIP:
        assert contract.schema_status.startswith("NATIVE_GREEN")
        assert contract.write_status.startswith("BLOCKED_")
        assert "pending" in contract.notes.casefold()
