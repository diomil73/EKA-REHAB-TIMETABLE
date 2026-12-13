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
        schema_status="HEADERS_A_J_KNOWN",
        write_status="BLOCKED_PENDING_NATIVE_OWNERSHIP",
        evidence_required=(
            "exact A:J header and row ownership",
            "restore-mutated Status column J only",
            "formula/style/comment/hyperlink preservation",
            "trailing-row reconciliation and table boundaries",
        ),
        notes="Restore changes Status in J; this does not authorize copying the A:J rectangle.",
    ),
    RestoreSheetOwnership(
        sheet_name="DAILY_CHANGE_LEDGER",
        schema_status="DUAL_SCHEMA_A_L_OR_A_S",
        write_status="BLOCKED_PENDING_VBA_PARITY_AND_NATIVE_OWNERSHIP",
        evidence_required=(
            "modern A:L and legacy A:S exact header dispatch",
            "modern Status/RestoredAt J/K mapping",
            "legacy Status/RestoredAt L/Q mapping",
            "DisplayRow L/S preservation",
            "VBA module parity with the Python mapping",
        ),
        notes="Python backend dual-schema dispatch passed native Excel; embedded VBA parity is not proven.",
    ),
    RestoreSheetOwnership(
        sheet_name="THERAPIST_DAILY",
        schema_status="MIXED_PURPOSE_LAYOUT",
        write_status="BLOCKED_PENDING_PANEL_AND_CONTROL_BOUNDARIES",
        evidence_required=(
            "patient-centric preview owned-cell map",
            "daily-change panel exact anchor and extent",
            "FormControls/shapes inventory and OnAction preservation",
            "formula/style/merged-cell preservation",
            "trailing-region reconciliation",
        ),
        notes="Targeted preview patches exist; worksheet also hosts a dynamic panel and controls.",
    ),
    RestoreSheetOwnership(
        sheet_name="MASTER_SCHEDULE",
        schema_status="SUPPORTED_11_OR_13_COLUMN_SCHEMAS",
        write_status="BLOCKED_PENDING_NATIVE_SCHEMA_AND_OBJECT_PROOF",
        evidence_required=(
            "11- and 13-column exact header/schema dispatch",
            "formula-template cells and generated projection ownership",
            "toolbar/header/out-of-schema sentinel preservation",
            "tables, names, validation, protection and drawing preservation",
        ),
        notes="Schema acceptance work exists; native five-sheet ownership has not been accepted.",
    ),
    RestoreSheetOwnership(
        sheet_name="DAILY_STATISTICS",
        schema_status="REPORT_A_C",
        write_status="BLOCKED_PENDING_NATIVE_REPORT_BOUNDARY_PROOF",
        evidence_required=(
            "report title guard",
            "A:C-only generated report boundary",
            "D onward sentinel preservation",
            "formula/style/merge and trailing-region preservation",
        ),
        notes="The report clear helper checks the title before clearing A:C; native Restore ownership is not proven.",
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
