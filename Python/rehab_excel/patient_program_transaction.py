"""In-memory two-sheet coordinator for grouped patient-program replacement.

This is deliberately not a durable workbook transaction. The caller must hold
exclusive workbook access, save once, close/reopen independently, and verify the
persisted result before reporting success.
"""
from __future__ import annotations

from collections.abc import Iterable, Mapping
from typing import Any

from openpyxl.utils import get_column_letter

from .patient_program_groups import WeeklySlotRecord
from .weekly_slots_writer import (
    replace_patient_treatment_partitions,
)


class PatientProgramTransactionError(RuntimeError):
    """A grouped two-sheet replacement failed and was rolled back in memory."""


_PROVIDER_HEADERS = {
    "ΦΘ": "ΦΘ_Θεραπευτής",
    "Ρομποτικό": "Ρομποτικό_Θεραπευτής",
    "Εργο": "Εργο_Θεραπευτής",
    "Λογο": "Λογο_Θεραπευτής",
    "Ψυχ": "Ψυχ_Ψυχολόγος",
}


def _header_columns(worksheet) -> dict[str, int]:
    result: dict[str, int] = {}
    for column in range(1, worksheet.max_column + 1):
        value = worksheet.cell(1, column).value
        if value is None or not str(value).strip():
            continue
        name = str(value).strip()
        if name in result:
            raise PatientProgramTransactionError(
                f"PATIENT_PLANNER contains duplicate header: {name}"
            )
        result[name] = column
    return result


def _snapshot_cells(worksheet, cells: set[tuple[int, int]]) -> dict[tuple[int, int], tuple[Any, str]]:
    return {
        address: (
            worksheet.cell(*address).value,
            worksheet.cell(*address).number_format,
        )
        for address in cells
    }


def _restore_cells(worksheet, snapshot: Mapping[tuple[int, int], tuple[Any, str]]) -> None:
    for (row, column), (value, number_format) in snapshot.items():
        worksheet.cell(row, column).value = value
        worksheet.cell(row, column).number_format = number_format


def replace_patient_program_partitions(
    planner_worksheet,
    weekly_worksheet,
    *,
    patients_worksheet,
    patient_id: str,
    planner_row: int,
    patients_row: int,
    partitions: Mapping[str, Iterable[WeeklySlotRecord]],
    inpatient_ids: Iterable[str],
    clear_treatments: Iterable[str] = (),
) -> dict[str, tuple[int, ...]]:
    """Replace selected grouped partitions and retire their legacy planner cells.

    Each key in partitions is one treatment whose complete weekly state is being
    replaced. Empty values are accepted only when the treatment is explicitly
    listed in clear_treatments. planner_row and patients_row are independent:
    the former locates the legacy projection cells, while the latter validates
    PatientID against the authoritative registry. The matching PATIENT_PLANNER
    time/day/provider cells are cleared so overlays cannot double-count legacy data.

    Both worksheets are snapshotted before the first write. Any failure restores
    both in-memory worksheets. This function never saves the workbook and cannot
    claim durable readback or native Excel acceptance.
    """
    patient_id = str(patient_id).strip()
    if not patient_id or planner_row < 2 or patients_row < 2:
        raise PatientProgramTransactionError(
            "Valid PatientID, PATIENT_PLANNER row and PATIENTS row are required"
        )
    if not partitions:
        raise PatientProgramTransactionError("At least one treatment partition is required")

    headers = _header_columns(planner_worksheet)
    # PATIENT_PLANNER A:E are formula projections from PATIENTS, so identity
    # must be resolved from the authoritative registry rather than formula text.
    observed_patient_id = str(patients_worksheet.cell(patients_row, 1).value or "").strip()
    if observed_patient_id.casefold() != patient_id.casefold():
        raise PatientProgramTransactionError(
            "PATIENTS registry row does not belong to the requested PatientID"
        )
    clear_set = {str(item).strip() for item in clear_treatments}
    normalized: dict[str, tuple[WeeklySlotRecord, ...]] = {}
    target_cells: set[tuple[int, int]] = set()
    target_columns: dict[str, tuple[int, int, int | None]] = {}

    for raw_treatment, raw_records in partitions.items():
        treatment = str(raw_treatment).strip()
        if not treatment or treatment in normalized:
            raise PatientProgramTransactionError("Blank or duplicate treatment partition")
        records = tuple(raw_records)
        if not records and treatment not in clear_set:
            raise PatientProgramTransactionError(
                f"Clearing {treatment} requires explicit clear_treatments authorization"
            )
        if treatment in clear_set and records:
            raise PatientProgramTransactionError(
                f"{treatment} cannot be both populated and explicitly cleared"
            )
        for record in records:
            if record.patient_id != patient_id or record.treatment != treatment:
                raise PatientProgramTransactionError(
                    "Grouped records must match the target patient and treatment"
                )

        time_header = f"{treatment}_Ώρα"
        days_header = f"{treatment}_Ημέρες"
        time_column = headers.get(time_header)
        days_column = headers.get(days_header)
        if time_column is None or days_column is None:
            raise PatientProgramTransactionError(
                f"PATIENT_PLANNER is missing required columns for {treatment}"
            )
        provider_header = _PROVIDER_HEADERS.get(treatment)
        provider_column = headers.get(provider_header) if provider_header else None
        expected_source = f"{get_column_letter(time_column)}{planner_row}".upper()
        if any(record.source_cell.strip().upper() != expected_source for record in records):
            raise PatientProgramTransactionError(
                f"Grouped {treatment} rows do not point to {expected_source}"
            )

        normalized[treatment] = records
        target_columns[treatment] = (time_column, days_column, provider_column)
        target_cells.add((planner_row, time_column))
        target_cells.add((planner_row, days_column))
        if provider_column is not None:
            target_cells.add((planner_row, provider_column))

    # The weekly writer only touches columns A:F; snapshot the complete existing
    # six-column source, including formats, and its original row boundary.
    original_weekly_max_row = weekly_worksheet.max_row
    weekly_cells = {
        (row, column)
        for row in range(1, original_weekly_max_row + 1)
        for column in range(1, 7)
    }
    planner_snapshot = _snapshot_cells(planner_worksheet, target_cells)
    weekly_snapshot = _snapshot_cells(weekly_worksheet, weekly_cells)

    try:
        written = replace_patient_treatment_partitions(
            weekly_worksheet,
            patient_id=patient_id,
            partitions=normalized,
            inpatient_ids=inpatient_ids,
            clear_treatments=clear_set,
        )

        for treatment, (time_column, days_column, provider_column) in target_columns.items():
            planner_worksheet.cell(planner_row, time_column).value = None
            planner_worksheet.cell(planner_row, days_column).value = None
            if provider_column is not None:
                planner_worksheet.cell(planner_row, provider_column).value = None

        return written
    except Exception as exc:
        _restore_cells(planner_worksheet, planner_snapshot)
        _restore_cells(weekly_worksheet, weekly_snapshot)
        if weekly_worksheet.max_row > original_weekly_max_row:
            weekly_worksheet.delete_rows(
                original_weekly_max_row + 1,
                weekly_worksheet.max_row - original_weekly_max_row,
            )
        if isinstance(exc, PatientProgramTransactionError):
            raise
        raise PatientProgramTransactionError(
            "Grouped patient-program replacement rolled back across both worksheets"
        ) from exc
