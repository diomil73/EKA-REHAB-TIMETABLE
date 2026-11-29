"""Transaction-safe in-memory replacement of grouped weekly-slot partitions.

The caller owns workbook locking and durable save/reopen. These functions perform
no filesystem I/O and never save a workbook themselves.
"""
from __future__ import annotations

from collections.abc import Iterable, Mapping

from rehab_excel.patient_program_groups import WeeklySlotRecord
from rehab_excel.weekly_slots_source import (
    HEADERS,
    SHEET_NAME,
    WEEKDAY_PATTERN,
    WeeklySlotsSourceError,
    read_weekly_slots_sheet,
)


class WeeklySlotsWriteError(RuntimeError):
    """A grouped weekly-slot replacement failed and was rolled back."""


def replace_patient_treatment_partitions(
    worksheet,
    *,
    patient_id: str,
    partitions: Mapping[str, Iterable[WeeklySlotRecord]],
    inpatient_ids: Iterable[str],
    clear_treatments: Iterable[str] = (),
) -> dict[str, tuple[int, ...]]:
    """Replace several complete patient/treatment partitions as one in-memory unit.

    All target partitions are staged before the full weekly source is validated.
    This allows a transaction to move one treatment away from another treatment's
    old slot without being rejected by an intermediate state. Empty partitions
    require explicit clear_treatments authorization.
    """
    patient_id = str(patient_id).strip()
    if not patient_id or not partitions:
        raise WeeklySlotsWriteError("PatientID and at least one partition are required")
    if tuple(worksheet.cell(1, col).value for col in range(1, 7)) != HEADERS:
        raise WeeklySlotsWriteError(f"{SHEET_NAME} headers differ from contract")

    clear_set = {str(item).strip() for item in clear_treatments}
    normalized: dict[str, tuple[WeeklySlotRecord, ...]] = {}
    for raw_treatment, raw_records in partitions.items():
        treatment = str(raw_treatment).strip()
        if not treatment or treatment in normalized:
            raise WeeklySlotsWriteError("Blank or duplicate treatment partition")
        records = tuple(raw_records)
        if not records and treatment not in clear_set:
            raise WeeklySlotsWriteError(
                f"Empty replacement for {treatment} requires explicit clear_treatments"
            )
        if treatment in clear_set and records:
            raise WeeklySlotsWriteError(
                f"{treatment} cannot be populated and explicitly cleared"
            )
        for record in records:
            if record.patient_id != patient_id or record.treatment != treatment:
                raise WeeklySlotsWriteError(
                    "Replacement contains a different patient/treatment"
                )
        if len({(r.weekday, r.start_time, r.source_cell) for r in records}) != len(records):
            raise WeeklySlotsWriteError("Duplicate replacement source rows")
        normalized[treatment] = records

    allowed_ids = tuple(str(item).strip() for item in inpatient_ids)
    try:
        read_weekly_slots_sheet(worksheet, inpatient_ids=allowed_ids)
    except WeeklySlotsSourceError as exc:
        raise WeeklySlotsWriteError("Existing weekly source is not safe to edit") from exc

    old_rows = {
        treatment: [
            row for row in range(2, worksheet.max_row + 1)
            if str(worksheet.cell(row, 1).value or "").strip() == patient_id
            and str(worksheet.cell(row, 2).value or "").strip() == treatment
        ]
        for treatment in normalized
    }
    original_max_row = worksheet.max_row
    next_append_row = max(2, original_max_row + 1)
    target_rows: dict[str, list[int]] = {}
    for treatment, records in normalized.items():
        reusable = old_rows[treatment][:len(records)]
        needed = max(0, len(records) - len(reusable))
        appended = list(range(next_append_row, next_append_row + needed))
        next_append_row += needed
        target_rows[treatment] = reusable + appended

    affected_rows = {
        row for rows in old_rows.values() for row in rows
    } | {
        row for rows in target_rows.values() for row in rows
    }
    snapshot = {
        (row, col): (
            worksheet.cell(row, col).value,
            worksheet.cell(row, col).number_format,
        )
        for row in affected_rows for col in range(1, 7)
    }
    try:
        for rows in old_rows.values():
            for row in rows:
                for col in range(1, 7):
                    worksheet.cell(row, col).value = None

        written: dict[str, tuple[int, ...]] = {}
        for treatment, records in normalized.items():
            rows = target_rows[treatment]
            for row, record in zip(rows, records):
                for col, value in enumerate(record.as_sheet_row(), start=1):
                    worksheet.cell(row, col).value = value
                worksheet.cell(row, 4).number_format = "hh:mm"
            written[treatment] = tuple(rows)

        reread = read_weekly_slots_sheet(worksheet, inpatient_ids=allowed_ids)
        for treatment, records in normalized.items():
            observed = {
                (
                    item.patient_id, item.treatment, item.day_pattern,
                    item.start_time, item.therapist_id,
                )
                for item in reread
                if item.patient_id == patient_id and item.treatment == treatment
            }
            expected = {
                (
                    record.patient_id, record.treatment,
                    WEEKDAY_PATTERN[record.weekday], record.start_time,
                    record.therapist_name,
                )
                for record in records
            }
            if observed != expected or len(observed) != len(records):
                raise WeeklySlotsWriteError(
                    f"Independent weekly source readback mismatch for {treatment}"
                )
        return written
    except Exception as exc:
        for (row, col), (value, number_format) in snapshot.items():
            worksheet.cell(row, col).value = value
            worksheet.cell(row, col).number_format = number_format
        if worksheet.max_row > original_max_row:
            for row in range(original_max_row + 1, worksheet.max_row + 1):
                if all(worksheet.cell(row, col).value is None for col in range(1, 7)):
                    worksheet.delete_rows(row, 1)
        if isinstance(exc, WeeklySlotsWriteError):
            raise
        raise WeeklySlotsWriteError("Weekly-slot replacement rolled back") from exc


def replace_patient_treatment_rows(
    worksheet,
    *,
    patient_id: str,
    treatment: str,
    records: Iterable[WeeklySlotRecord],
    inpatient_ids: Iterable[str],
    allow_clear: bool = False,
) -> tuple[int, ...]:
    """Backward-compatible single-partition wrapper."""
    result = replace_patient_treatment_partitions(
        worksheet,
        patient_id=patient_id,
        partitions={treatment: tuple(records)},
        inpatient_ids=inpatient_ids,
        clear_treatments=(treatment,) if allow_clear else (),
    )
    return result[str(treatment).strip()]
