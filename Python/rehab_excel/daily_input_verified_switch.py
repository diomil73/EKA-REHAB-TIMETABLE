"""Join both daily-input archives before a native date switch is permitted.

No scheduling approval, workbook mutation or UI action. The caller must obtain
all inputs from one unchanged authoritative workbook and rebuild projections
from incoming.applied_result (never incoming.draft). Replacement validation,
projection readback and native rollback remain additional transaction gates.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date

from .daily_input_applied_archive import APPLIED_SHEET, applied_archive_rows, read_applied_archive
from .daily_input_applied_state import VerifiedDayInput, verify_day_input
from .daily_input_day_switch import DailyInputDaySwitchError, DailyInputDaySwitchPlan
from .daily_input_draft_archive import ARCHIVE_SHEET, archive_rows, capture_daily_input, read_archive_sheet
from .daily_input_reader import _parse_date


@dataclass(frozen=True)
class VerifiedSwitchInputs:
    outgoing: VerifiedDayInput = field(repr=False)
    incoming: VerifiedDayInput = field(repr=False)
    draft_rows: tuple = field(repr=False)
    applied_rows: tuple = field(repr=False)


def verify_switch_inputs(*, plan, applied_grids, ledger_sheet, patients, sessions,
                         therapist_names, replacement_record_dates,
                         initialize_new_target=False):
    """Check both dates and preserve exact draft and applied membership.

    A never-used target can be initialized explicitly, with no existing draft,
    applied record, ledger row or replacement record (including restored).
    Missing evidence for a previously used day is not an empty programme.
    Finalized-date and source-hash checks belong to plan preparation.
    """
    if not isinstance(plan, DailyInputDaySwitchPlan):
        raise DailyInputDaySwitchError("Expected validated date-switch plan")
    existing = tuple(applied_grids)
    applied_archive_rows(existing)
    by_date = {grid.service_date: grid for grid in existing}
    source, target = plan.outgoing.service_date, plan.incoming.service_date
    if source == target or source not in by_date:
        raise DailyInputDaySwitchError("Missing outgoing applied evidence")
    had_draft = any(d.service_date == target for d in plan.saved_before)
    dates = tuple(replacement_record_dates)
    if any(type(day) is not date for day in dates):
        raise DailyInputDaySwitchError("Invalid replacement date inventory")
    if target not in by_date:
        if (initialize_new_target is not True or had_draft or target in dates
                or archive_rows((plan.incoming,)) != archive_rows((plan.incoming.empty_for(target),))):
            raise DailyInputDaySwitchError("Missing incoming applied evidence")
        for row in ledger_sheet.iter_rows(min_row=2, max_col=12, values_only=True):
            if any(v is not None for v in row) and _parse_date(row[1]) == target:
                raise DailyInputDaySwitchError("Target already has daily change history")
        by_date[target] = plan.incoming.empty_for(target)
    elif initialize_new_target or not had_draft:
        raise DailyInputDaySwitchError("Existing target requires its stored draft and applied evidence")

    patients, sessions, therapist_names = tuple(patients), tuple(sessions), tuple(therapist_names)
    def verify(grid):
        return verify_day_input(draft=grid, applied_grid=by_date[grid.service_date],
                                ledger_sheet=ledger_sheet, patients=patients,
                                sessions=(s for s in sessions if s.session_date == grid.service_date),
                                therapist_names=therapist_names)
    outgoing = verify(plan.outgoing)
    incoming = verify(plan.incoming)
    drafts = {grid.service_date: grid for grid in plan.saved_after}
    drafts[target] = plan.incoming
    return VerifiedSwitchInputs(outgoing, incoming, archive_rows(drafts.values()),
                                applied_archive_rows(by_date.values()))


def verify_switch_storage_readback(workbook, expected: VerifiedSwitchInputs):
    """Post-save check on both complete archives and the visible input grid."""
    if any(name not in workbook.sheetnames for name in ("DAILY_INPUT", ARCHIVE_SHEET, APPLIED_SHEET)):
        raise DailyInputDaySwitchError("Date-switch storage missing after save")
    raw = workbook[ARCHIVE_SHEET]
    if raw.sheet_state != "veryHidden" or not raw.protection.sheet:
        raise DailyInputDaySwitchError("Draft archive is not protected and veryHidden")
    visible = capture_daily_input(workbook["DAILY_INPUT"], parse_date=_parse_date)
    if (archive_rows((visible,)) != archive_rows((expected.incoming.draft,))
            or archive_rows(read_archive_sheet(raw)) != expected.draft_rows
            or applied_archive_rows(read_applied_archive(workbook[APPLIED_SHEET])) != expected.applied_rows):
        raise DailyInputDaySwitchError("Date-switch storage readback mismatch")


@dataclass(frozen=True)
class SwitchDayContext:
    service_date: date
    base_entries: tuple = field(repr=False)
    sessions: tuple = field(repr=False)
    replacements: tuple = field(repr=False)


@dataclass(frozen=True)
class SwitchSourceContext:
    patients: tuple = field(repr=False)
    therapist_names: tuple = field(repr=False)
    replacement_record_dates: frozenset[date] = field(repr=False)
    outgoing: SwitchDayContext = field(repr=False)
    incoming: SwitchDayContext = field(repr=False)
    stable_entries: tuple = field(default=(),repr=False)


def read_switch_source_context(path, source_date, target_date, *, baseline_date):
    """Use the same canonical readers as ordinary ApplyDailyInputPreview."""
    from .daily_input_projection_preflight import read_dated_recurring_source, _provider_roster
    from .student_registry import read_students
    from .daily_input_therapist_projection_readback import _name
    from rehab_core.models import ReplacementProviderKind
    from .daily_replacement_facts import read_daily_replacement_fact_rows, read_daily_replacement_facts
    from .patient_registry_source import read_patient_registry
    from .reader import read_settings

    patients = tuple(read_patient_registry(path))
    settings = read_settings(path)
    stable, changes, _, dated = read_dated_recurring_source(
        path,patients=patients,baseline_date=baseline_date,service_dates=(source_date,target_date),
    )
    students=tuple(read_students(path))
    providers,_=_provider_roster(settings,students)
    student_ids={item.student_id for item in students}
    by_date={day:(entries,sessions) for day,entries,sessions in dated}
    records = read_daily_replacement_fact_rows(path, include_restored=True)

    def day_context(day):
        active,sessions=by_date[day]
        if any(entry.therapist_id is not None and _name(entry.therapist_id) not in providers for entry in active):
            raise DailyInputDaySwitchError("Dated recurring provider outside roster")
        replacements=tuple(read_daily_replacement_facts(path,sessions=sessions,target_date=day))
        for replacement in replacements:
            if (replacement.replacement_provider_kind==ReplacementProviderKind.THERAPIST
                    and _name(replacement.replacement_therapist_id) not in providers):
                raise DailyInputDaySwitchError("Dated cover provider outside roster")
            if (replacement.replacement_provider_kind==ReplacementProviderKind.STUDENT
                    and replacement.replacement_therapist_id not in student_ids):
                raise DailyInputDaySwitchError("Dated student cover outside roster")
        return SwitchDayContext(day,active,sessions,replacements)

    return SwitchSourceContext(patients, tuple(settings.therapist_names),
                               frozenset(f.replacement_date for f in records),
                               day_context(source_date), day_context(target_date), stable if changes else ())


@dataclass(frozen=True)
class PreparedVerifiedDaySwitch:
    source_sha256: str = field(repr=False)
    verified: VerifiedSwitchInputs = field(repr=False)
    context: SwitchSourceContext = field(repr=False)
    outgoing_reconciliation_issues: tuple = field(default=(),repr=False)
    incoming_reconciliation_issues: tuple = field(default=(),repr=False)

    def require_incoming_reconciled(self):
        if self.incoming_reconciliation_issues:
            raise DailyInputDaySwitchError("Incoming applied programme needs existing replacement reconciliation")


def prepare_verified_open_day_switch(workbook_path, *, expected_current_date, target_date,
                                     initialize_new_target=False, baseline_date=None):
    """Source-bound read-only preparation for the native transaction.

    Existing archives must already have been installed with genuine applied
    evidence. This never auto-provisions an archive or promotes legacy drafts.
    Replacement facts are checked against materialized base sessions by their
    existing reader, and known hard reconciliation issues use the existing
    Apply classifier on confirmed (not draft) facts. Incoming unresolved
    issues block the parent projection handoff; outgoing issues are retained
    without silently finalizing today's date. Full availability/exception
    revalidation and view rebuild remain required before native application.
    """
    from pathlib import Path
    from openpyxl import load_workbook
    from .authoritative_commit import file_sha256
    from .daily_input_switch_preparation import prepare_open_day_switch

    if (type(baseline_date) is not date or type(expected_current_date) is not date
            or type(target_date) is not date or baseline_date > min(expected_current_date,target_date)):
        raise DailyInputDaySwitchError("Explicit programme baseline date required for switching")
    path = Path(workbook_path).resolve()
    prepared = prepare_open_day_switch(path, expected_current_date=expected_current_date,
                                       target_date=target_date)
    context = read_switch_source_context(path, expected_current_date, target_date, baseline_date=baseline_date)
    if (context.outgoing.service_date != expected_current_date
            or context.incoming.service_date != target_date):
        raise DailyInputDaySwitchError("Date-switch context does not match selected dates")
    wb = load_workbook(path, read_only=False, data_only=False)
    try:
        if any(name not in wb.sheetnames for name in (APPLIED_SHEET, "DAILY_CHANGE_LEDGER")):
            raise DailyInputDaySwitchError("Missing applied archive or canonical daily change ledger")
        verified = verify_switch_inputs(
            plan=prepared.day_plan, applied_grids=read_applied_archive(wb[APPLIED_SHEET]),
            ledger_sheet=wb["DAILY_CHANGE_LEDGER"], patients=context.patients,
            sessions=(*context.outgoing.sessions, *context.incoming.sessions),
            therapist_names=context.therapist_names,
            replacement_record_dates=context.replacement_record_dates,
            initialize_new_target=initialize_new_target,
        )
    finally:
        wb.close()
    from .daily_input_parent_replacement_reconciliation import collect_replacement_reconciliation_issues
    def issues(day, applied):
        return collect_replacement_reconciliation_issues(
            existing=day.replacements,session_by_id={s.session_id:s for s in day.sessions},
            daily=applied.applied_result,base_entries=day.base_entries,
        )
    outgoing_issues=issues(context.outgoing,verified.outgoing)
    incoming_issues=issues(context.incoming,verified.incoming)
    if file_sha256(path) != prepared.source_sha256:
        raise DailyInputDaySwitchError("Source changed during verified date-switch preparation")
    return PreparedVerifiedDaySwitch(prepared.source_sha256, verified, context,outgoing_issues,incoming_issues)
