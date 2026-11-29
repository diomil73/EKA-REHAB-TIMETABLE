"""Transaction-safe in-memory replacement of one patient's treatment rows.

The caller owns workbook locking and durable save/reopen. This function performs
no filesystem I/O and never saves a workbook itself.
"""
from __future__ import annotations

from typing import Iterable

from rehab_excel.patient_program_groups import WeeklySlotRecord
from rehab_excel.weekly_slots_source import (
    HEADERS,
    SHEET_NAME,
    WeeklySlotsSourceError,
    read_weekly_slots_sheet,
)


class WeeklySlotsWriteError(RuntimeError):
    """A grouped weekly-slot replacement failed and was rolled back."""


def replace_patient_treatment_rows(
    worksheet,
    *,
    patient_id: str,
    treatment: str,
    records: Iterable[WeeklySlotRecord],
    inpatient_ids: Iterable[str],
    allow_clear: bool = False,
) -> tuple[int, ...]:
    """Replace exactly one patient/treatment partition, verifying before return.

    Existing row positions are reused first; extra rows are appended. Surplus old
    rows are cleared, not deleted, so unrelated worksheet row coordinates remain
    stable. Cell values and number formats are snapshotted and restored on error.
    The caller must persist and independently reopen the workbook afterwards.
    """
    patient_id = str(patient_id).strip()
    treatment = str(treatment).strip()
    if not patient_id or not treatment:
        raise WeeklySlotsWriteError("PatientID and treatment are required")
    header = tuple(worksheet.cell(1, col).value for col in range(1, 7))
    if header != HEADERS:
        raise WeeklySlotsWriteError(f"{SHEET_NAME} headers differ from contract")

    records = tuple(records)
    if not records and not allow_clear:
        raise WeeklySlotsWriteError("Empty replacement requires explicit allow_clear=True")
    for record in records:
        if record.patient_id != patient_id or record.treatment != treatment:
            raise WeeklySlotsWriteError("Replacement contains a different patient/treatment")
    if len({(r.weekday, r.start_time, r.source_cell) for r in records}) != len(records):
        raise WeeklySlotsWriteError("Duplicate replacement source rows")

    allowed_ids = tuple(str(item).strip() for item in inpatient_ids)
    # Validate the pre-existing sheet before touching it.
    try:
        read_weekly_slots_sheet(worksheet, inpatient_ids=allowed_ids)
    except WeeklySlotsSourceError as exc:
        raise WeeklySlotsWriteError("Existing weekly source is not safe to edit") from exc

    old_rows = [
        row for row in range(2, worksheet.max_row + 1)
        if str(worksheet.cell(row, 1).value or "").strip() == patient_id
        and str(worksheet.cell(row, 2).value or "").strip() == treatment
    ]
    first_row = old_rows[0] if old_rows else max(2, worksheet.max_row + 1)
    target_rows = [first_row + index for index in range(max(len(old_rows), len(records)))]
    # Reuse non-contiguous old rows where possible, then append only the deficit.
    target_rows = old_rows[:len(records)] + [
        max(2, worksheet.max_row + 1 + index)
        for index in range(max(0, len(records) - len(old_rows)))
    ]
    original_max_row = worksheet.max_row
    affected_rows = sorted(set(old_rows + target_rows))
    snapshot = {
        (row, col): (
            worksheet.cell(row, col).value,
            worksheet.cell(row, col).number_format,
        )
        for row in affected_rows for col in range(1, 7)
    }
    try:
        for row in old_rows:
            for col in range(1, 7):
                worksheet.cell(row, col).value = None

        written_rows = []
        for row, record in zip(target_rows, records):
            for col, value in enumerate(record.as_sheet_row(), start=1):
                worksheet.cell(row, col).value = value
            worksheet.cell(row, 4).number_format = "hh:mm"
            written_rows.append(row)

        # Re-read the complete source. This validates all unaffected rows and
        # all cross-specialty conflicts, not only the newly written partition.
        reread = read_weekly_slots_sheet(
            worksheet, inpatient_ids=allowed_ids
        )
        observed = {
            (item.patient_id, item.treatment, item.day_pattern, item.start_time, item.therapist_id)
            for item in reread
            if item.patient_id == patient_id and item.treatment == treatment
        }
        expected = {
            (
                record.patient_id,
                record.treatment,
                {"ΔΕ": "Δε", "ΤΡ": "Τρ", "ΤΕ": "Τε", "ΠΕ": "Πε", "ΠΑ": "Πα"}[record.weekday],
                record.start_time,
                record.therapist_name,
            )
            for record in records
        }
        if observed != expected or len(observed) != len(records):
            raise WeeklySlotsWriteError("Independent weekly source readback mismatch")
        return tuple(written_rows)
    except Exception as exc:
        for (row, col), (value, number_format) in snapshot.items():
            worksheet.cell(row, col).value = value
            worksheet.cell(row, col).number_format = number_format
        # Any rows appended by this attempt are now blank; remove only the
        # appended tail created by this function.
        if worksheet.max_row > original_max_row:
            for row in range(original_max_row + 1, worksheet.max_row + 1):
                if all(worksheet.cell(row, col).value is None for col in range(1, 7)):
                    worksheet.delete_rows(row, 1)
        if isinstance(exc, WeeklySlotsWriteError):
            raise
        raise WeeklySlotsWriteError("Weekly-slot replacement rolled back") from exc
