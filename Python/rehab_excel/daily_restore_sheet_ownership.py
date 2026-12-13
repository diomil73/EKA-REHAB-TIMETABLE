"""Fail-closed ownership inventory for the five-sheet in-session Restore commit.

This module is deliberately descriptive. It does not write workbooks and does not
authorize the VBA bridge to synchronize any sheet. A sheet becomes writable only
after its exact schema, owned cells, ancillary objects, and trailing-region policy
have independent native Excel evidence.
"""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class RestoreSheetOwnership:
    sheet_name: str
    schema_status: str
    write_status: str
    evidence_required: tuple[str, ...]
    notes: str


RESTORE_SHEET_OWNERSHIP: tuple[RestoreSheetOwnership, ...] = (
    RestoreSheetOwnership(
        sheet_name="DAILY_REPLACEMENT_FACTS",
        schema_status="NATIVE_GREEN_A_J",
        write_status="BLOCKED_PENDING_INTEGRATED_ADAPTER",
        evidence_required=(
            "integrated adapter must revalidate exact A:J headers and immutable row identity",
            "write only J/Status for selected unique ReplacementId rows",
            "snapshot and verify status cells plus VeryHidden visibility",
            "preserve headers, historical fields, formulas/styles/comments/hyperlinks and trailing rows",
        ),
        notes="Isolated native A:J ownership probe is GREEN; integrated five-sheet transaction adapter is not implemented.",
    ),
    RestoreSheetOwnership(
        sheet_name="DAILY_CHANGE_LEDGER",
        schema_status="NATIVE_GREEN_DUAL_SCHEMA_A_L_OR_A_S",
        write_status="BLOCKED_PENDING_INSTALLED_RENDERER_AND_INTEGRATED_ADAPTER",
        evidence_required=(
            "exact modern A:L or legacy A:S header dispatch",
            "embedded VBA marker must match detected schema (MODERN_A_L / LEGACY_A_S)",
            "write only mapped Status/RestoredAt columns; preserve DisplayRow L/S",
            "integrate ledger panel renderer and control snapshots into transaction",
        ),
        notes="Isolated native dual-schema ownership probe is GREEN; final-shell renderer identity and integrated transaction remain unproven.",
    ),
    RestoreSheetOwnership(
        sheet_name="THERAPIST_DAILY",
        schema_status="NATIVE_GREEN_MIXED_PURPOSE_LAYOUT",
        write_status="BLOCKED_PENDING_INTEGRATED_PANEL_AND_CONTROL_ADAPTER",
        evidence_required=(
            "consume only the patient-centric preview's validated cell patch set",
            "resolve and snapshot the daily-change panel anchor and dynamic extent",
            "snapshot/restore shapes, FormControls and exact OnAction values",
            "preserve formulas, merged cells, program schedule and foreign objects",
            "verify panel and controls after both commit and rollback",
        ),
        notes="Isolated native renderer/control ownership probe is GREEN; preview-to-live integration and transactional control rollback remain unproven.",
    ),
    RestoreSheetOwnership(
        sheet_name="MASTER_SCHEDULE",
        schema_status="NATIVE_GREEN_11_OR_13_COLUMN_SCHEMAS",
        write_status="BLOCKED_PENDING_INTEGRATED_ADAPTER",
        evidence_required=(
            "revalidate exact 11- or 13-column schema and formula-template row",
            "commit only the dynamic generated projection region",
            "preserve toolbar/header and out-of-schema N/P sentinels",
            "snapshot and verify tables, names, validation, protection and drawings",
        ),
        notes="Isolated native 11/13-column ownership probe is GREEN; integrated five-sheet commit and rollback remain unproven.",
    ),
    RestoreSheetOwnership(
        sheet_name="DAILY_STATISTICS",
        schema_status="NATIVE_GREEN_REPORT_A_C",
        write_status="BLOCKED_PENDING_INTEGRATED_ADAPTER",
        evidence_required=(
            "retain report-title identity guard and bounded A:C-only rebuild",
            "snapshot/restore A:C contents, formatting and merged title region",
            "preserve D onward values, formulas, formats and shapes",
            "verify column widths and report extent after commit and rollback",
        ),
        notes="Isolated native A:C ownership probe is GREEN; integrated five-sheet transaction adapter is not implemented.",
    ),
)

RESTORE_SHEET_NAMES = tuple(item.sheet_name for item in RESTORE_SHEET_OWNERSHIP)


def get_restore_sheet_ownership(sheet_name: str) -> RestoreSheetOwnership:
    """Return one exact sheet contract; reject unknown names closed."""
    for item in RESTORE_SHEET_OWNERSHIP:
        if item.sheet_name == sheet_name:
            return item
    raise KeyError(f"Unknown Restore sheet: {sheet_name!r}")


def restore_sheet_write_authorized(sheet_name: str) -> bool:
    """No sheet is writable until a separate native acceptance changes its status."""
    return get_restore_sheet_ownership(sheet_name).write_status == "NATIVE_ACCEPTED"
