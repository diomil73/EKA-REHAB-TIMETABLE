"""Fail-closed ownership inventory for the five-sheet in-session Restore commit.

The five production-specific adapters and their coordinator wiring now exist.
This inventory remains descriptive and does not authorize workbook writes:
the 2026-12-14 isolated synthetic native five-adapter transaction/rollback
acceptance is GREEN. Full private application integration and operational
acceptance remain unproven; no sheet may be marked NATIVE_ACCEPTED.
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


_BLOCKED = "BLOCKED_PENDING_PRIVATE_INTEGRATION_AND_OPERATIONAL_ACCEPTANCE"

RESTORE_SHEET_OWNERSHIP: tuple[RestoreSheetOwnership, ...] = (
    RestoreSheetOwnership(
        sheet_name="DAILY_REPLACEMENT_FACTS",
        schema_status="NATIVE_GREEN_A_J",
        write_status=_BLOCKED,
        evidence_required=(
            "adapter validates exact A:J headers and immutable A:I row identity",
            "write only J/Status for selected unique ReplacementId rows",
            "snapshot and verify status cells plus VeryHidden visibility",
            "native integrated commit/rollback and Save/Close/ReadOnly-Reopen proof",
        ),
        notes="Production-specific adapter is implemented and wired; isolated A:J native proof is GREEN; five-adapter synthetic native transaction/rollback GREEN (2026-12-14); private integration and operational acceptance pending.",
    ),
    RestoreSheetOwnership(
        sheet_name="DAILY_CHANGE_LEDGER",
        schema_status="NATIVE_GREEN_DUAL_SCHEMA_A_L_OR_A_S; TRANSFORMED_BRIDGE_PENDING",
        write_status=_BLOCKED,
        evidence_required=(
            "exact modern A:L or legacy A:S header dispatch",
            "embedded VBA marker must match detected schema (MODERN_A_L / LEGACY_A_S)",
            "write only mapped Status/RestoredAt columns; preserve DisplayRow L/S",
            "modern A:L in-session bridge module must match exact transformed source in preview and target",
            "native integrated ledger/panel commit and rollback proof",
        ),
        notes="Dual-schema adapter and modern A:L bridge transformer are implemented; prior native marker proof covered the base renderer only, so transformed-module readback in the final integrated private application remains unproven. Synthetic five-adapter rollback GREEN (2026-12-14); in-session transaction currently requires MODERN_A_L; operational acceptance pending.",
    ),
    RestoreSheetOwnership(
        sheet_name="THERAPIST_DAILY",
        schema_status="NATIVE_GREEN_MIXED_PURPOSE_LAYOUT; TRANSFORMED_BRIDGE_PENDING",
        write_status=_BLOCKED,
        evidence_required=(
            "consume only the patient-centric preview's validated cell patch set",
            "verify patch values and presentation against the open preview workbook",
            "resolve and snapshot the daily-change panel anchor and dynamic extent",
            "snapshot/restore shapes, FormControls and exact OnAction values",
            "preserve formulas, merged cells, program schedule and foreign objects",
            "verify panel, controls and patched cells after commit and rollback",
            "native integrated Save/Close/ReadOnly-Reopen proof",
        ),
        notes="Adapter implementation now binds patches to the preview and verifies exact module source in both workbooks; isolated renderer/control native proof is GREEN for the base module; final integrated private transformed bridge remains unaccepted; synthetic five-adapter transaction/rollback GREEN (2026-12-14); operational acceptance pending.",
    ),
    RestoreSheetOwnership(
        sheet_name="MASTER_SCHEDULE",
        schema_status="NATIVE_GREEN_11_OR_13_COLUMN_SCHEMAS",
        write_status=_BLOCKED,
        evidence_required=(
            "revalidate exact 11- or 13-column schema and formula-template row",
            "validate PATIENT_PLANNER PatientID identity for every projected row",
            "commit only the dynamic generated projection region",
            "preserve toolbar/header and out-of-schema N/P sentinels",
            "snapshot and verify tables, names, protection and drawings",
            "native integrated commit/rollback and reopen proof",
        ),
        notes="Production-specific adapter is implemented and checks planner identity for both supported schemas; isolated 11/13-column ownership probes are GREEN; synthetic integrated five-adapter native rollback GREEN (2026-12-14); private workbook integration and operational acceptance pending.",
    ),
    RestoreSheetOwnership(
        sheet_name="DAILY_STATISTICS",
        schema_status="NATIVE_GREEN_REPORT_A_C",
        write_status=_BLOCKED,
        evidence_required=(
            "retain report-title identity guard and bounded A:C-only rebuild",
            "snapshot/restore A:C contents, formatting and merged title region",
            "preserve D onward values, formulas, formats and shapes",
            "verify column widths and report extent after commit and rollback",
            "native integrated Save/Close/ReadOnly-Reopen proof",
        ),
        notes="Production-specific A:C adapter is implemented and wired; isolated report ownership probe is GREEN; synthetic integrated five-adapter native rollback GREEN (2026-12-14); private workbook integration and operational acceptance pending.",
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
    """No sheet is writable until independent private integration and operational acceptance."""
    return get_restore_sheet_ownership(sheet_name).write_status == "NATIVE_ACCEPTED"
