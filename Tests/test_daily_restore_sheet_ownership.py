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
def test_every_restore_sheet_remains_fail_closed_until_integrated_acceptance(sheet_name):
    contract = get_restore_sheet_ownership(sheet_name)
    assert contract.write_status.startswith("BLOCKED_")
    assert restore_sheet_write_authorized(sheet_name) is False
    assert contract.evidence_required


def test_daily_replacement_facts_does_not_confuse_status_column_with_whole_sheet_ownership():
    contract = get_restore_sheet_ownership("DAILY_REPLACEMENT_FACTS")
    assert contract.schema_status == "NATIVE_GREEN_A_J"
    assert "write only J/Status for selected unique ReplacementId rows" in contract.evidence_required
    assert "integrated five-sheet transaction adapter is not implemented" in contract.notes


def test_ledger_contract_keeps_both_schema_mappings_and_display_row_sentinels():
    contract = get_restore_sheet_ownership("DAILY_CHANGE_LEDGER")
    assert contract.schema_status == "NATIVE_GREEN_DUAL_SCHEMA_A_L_OR_A_S"
    assert "embedded VBA marker must match detected schema (MODERN_A_L / LEGACY_A_S)" in contract.evidence_required
    assert "write only mapped Status/RestoredAt columns; preserve DisplayRow L/S" in contract.evidence_required
    assert "integrate ledger panel renderer and control snapshots into transaction" in contract.evidence_required
    assert "embedded VBA marker must match detected schema (MODERN_A_L / LEGACY_A_S)" in contract.evidence_required


def test_therapist_daily_contract_requires_dynamic_panel_and_controls():
    contract = get_restore_sheet_ownership("THERAPIST_DAILY")
    assert "resolve and snapshot the daily-change panel anchor and dynamic extent" in contract.evidence_required
    assert "snapshot/restore shapes, FormControls and exact OnAction values" in contract.evidence_required


def test_master_contract_requires_both_schemas_and_out_of_schema_sentinels():
    contract = get_restore_sheet_ownership("MASTER_SCHEDULE")
    assert "revalidate exact 11- or 13-column schema and formula-template row" in contract.evidence_required
    assert "preserve toolbar/header and out-of-schema N/P sentinels" in contract.evidence_required


def test_statistics_contract_is_limited_to_report_columns_a_to_c():
    contract = get_restore_sheet_ownership("DAILY_STATISTICS")
    assert "retain report-title identity guard and bounded A:C-only rebuild" in contract.evidence_required
    assert "preserve D onward values, formulas, formats and shapes" in contract.evidence_required


def test_unknown_sheet_is_rejected_closed():
    with pytest.raises(KeyError, match="Unknown Restore sheet"):
        get_restore_sheet_ownership("PATIENTS")


def test_all_isolated_native_probes_are_recorded_green_without_authorizing_integrated_writes():
    for contract in RESTORE_SHEET_OWNERSHIP:
        assert contract.schema_status.startswith("NATIVE_GREEN")
        assert contract.write_status.startswith("BLOCKED_")
        assert any(token in contract.notes.casefold() for token in ("unproven", "not implemented"))
