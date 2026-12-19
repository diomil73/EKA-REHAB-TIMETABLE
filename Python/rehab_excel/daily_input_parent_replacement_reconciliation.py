"""Selective restoration owned by the H10 parent, not a second transaction.

This is a noninstalled transaction component. It identifies exactly which
existing covers need reconciliation, prepares an explicit selection of them,
and stages RESTORED markers on the parent's already-open workbook. It does
not choose an operator decision, save, reopen, promote, or authorize Apply.
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import date
from pathlib import Path

from rehab_core.models import AbsenceKind, ReplacementProviderKind
from rehab_core.daily_state import DailySessionStatus, build_daily_session_states
from rehab_core.patient_schedule import validate_daily_replacement_patient_slot

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import _read_journal
from .daily_input_journal import JOURNAL_SHEET, decode_operation_journal
from .daily_input_journal_sheet import read_native_journal_rows
from .daily_input_operation import DailyInputOperationPhase
from .daily_input_parent_initial_checkpoint import VerifiedParentInitialCheckpoint
from .daily_input_projection_preflight import _provider_roster, _validate_shared_slot_approvals
from .daily_input_therapist_projection_expected import (
    TherapistDailyExpectedGrid, build_therapist_daily_expected_grid,
)
from .daily_replacement_facts import (
    ACTIVE_STATUS, RESTORED_STATUS, HEADERS, SHEET_NAME,
    DailyReplacementFactRow, read_daily_replacement_fact_rows,
    build_daily_replacement_fact_rows, _parse_date, _parse_time, _provider_kind,
)


class ParentReplacementReconciliationError(RuntimeError):
    """Parent must retain evidence and handle failure; no local recovery."""


@dataclass(frozen=True)
class ReplacementReconciliationIssue:
    replacement_id: str
    target_session_id: str
    service_date: date
    reasons: tuple[str, ...]


def collect_replacement_reconciliation_issues(*, existing, session_by_id, daily, base_entries):
    """Classify hard changes; do not infer a new restore or override policy."""
    issues = []
    for replacement in existing:
        target = session_by_id.get(replacement.target_session_id)
        reasons = []
        if (target is None or target.session_date != replacement.replacement_date
                or target.patient_id != replacement.patient_id
                or target.therapist_id != replacement.original_therapist_id):
            reasons.append("TARGET_IDENTITY_CHANGED")
        else:
            try:
                validate_daily_replacement_patient_slot(
                    entries=base_entries, target_session=target,
                    replacement_time=replacement.replacement_time,
                )
            except ValueError:
                reasons.append("CROSS_SPECIALTY_CONFLICT")
            if any(cancellation.applies_to(target) for cancellation in daily.cancellations):
                reasons.append("TARGET_CANCELLED")
            if any(
                absence.absence_kind == AbsenceKind.PATIENT
                and absence.subject_id == target.patient_id
                and (absence.covers(target.session_date, target.start_time)
                     or absence.covers(target.session_date, replacement.replacement_time))
                for absence in daily.absences
            ):
                reasons.append("PATIENT_ABSENT")
            if not any(
                absence.absence_kind == AbsenceKind.THERAPIST
                and absence.subject_id == target.therapist_id
                and absence.covers(target.session_date, target.start_time)
                for absence in daily.absences
            ):
                reasons.append("ORIGINAL_PROVIDER_RETURNED")
            if (replacement.replacement_provider_kind == ReplacementProviderKind.THERAPIST
                    and any(
                        absence.absence_kind == AbsenceKind.THERAPIST
                        and absence.subject_id == replacement.replacement_therapist_id
                        and absence.covers(target.session_date, replacement.replacement_time)
                        for absence in daily.absences
                    )):
                reasons.append("REPLACEMENT_PROVIDER_ABSENT")
        if reasons:
            issues.append(ReplacementReconciliationIssue(
                replacement.replacement_id, replacement.target_session_id,
                replacement.replacement_date, tuple(reasons),
            ))
    return tuple(issues)


@dataclass(frozen=True)
class ParentReplacementRestorePlan:
    operation_id: str
    service_date: date
    checkpoint_sha256: str
    snapshot_sha256: str
    selected_ids: tuple[str, ...] = field(repr=False)
    issues: tuple[ReplacementReconciliationIssue, ...] = field(repr=False)
    before_rows: tuple[DailyReplacementFactRow, ...] = field(repr=False)
    after_rows: tuple[DailyReplacementFactRow, ...] = field(repr=False)
    retained_assignments: tuple = field(repr=False)


def _require_checkpoint(checkpoint):
    if type(checkpoint) is not VerifiedParentInitialCheckpoint:
        raise ParentReplacementReconciliationError("Verified parent checkpoint required")
    facts = checkpoint.readback.preflight
    if (checkpoint.operation.phase != DailyInputOperationPhase.PREPARED
            or checkpoint.operation.revision != 0
            or checkpoint.operation.service_date != facts.service_date.isoformat()
            or checkpoint.checkpoint_path.is_symlink()
            or checkpoint.prepared_snapshot.is_symlink()
            or checkpoint.checkpoint_path.samefile(checkpoint.prepared_snapshot)
            or file_sha256(checkpoint.checkpoint_path) != checkpoint.checkpoint_sha256
            or file_sha256(checkpoint.prepared_snapshot) != checkpoint.snapshot_sha256
            or facts.source_workbook_sha256 != checkpoint.checkpoint_sha256
            or checkpoint.readback.source_workbook_sha256 != checkpoint.checkpoint_sha256):
        raise ParentReplacementReconciliationError("Reconciliation source identity changed")
    rows = _read_journal(checkpoint.checkpoint_path)
    history = decode_operation_journal(rows)
    if (not history or history[-1] != checkpoint.operation
            or rows != checkpoint.prior_rows
            or _read_journal(checkpoint.prepared_snapshot) != rows):
        raise ParentReplacementReconciliationError("Reconciliation journal changed")
    return facts


def prepare_parent_replacement_restore(checkpoint, *, selected_ids: tuple[str, ...]):
    """Select exact flagged ACTIVE records; selection is not decision authority.

    Only the existing policy/operator decision may select records for restore.
    Never silently restore all flagged records, and never touch other days or
    unaffected decisions. Unselected issues remain unresolved for the parent.
    """
    facts = _require_checkpoint(checkpoint)
    if (type(selected_ids) is not tuple or not selected_ids
            or any(type(value) is not str or not value.strip() or value != value.strip()
                   for value in selected_ids)
            or len(set(selected_ids)) != len(selected_ids)):
        raise ParentReplacementReconciliationError("Explicit unique restore identities required")
    issues = collect_replacement_reconciliation_issues(
        existing=facts.replacements, session_by_id={s.session_id: s for s in facts.sessions},
        daily=facts.daily_input, base_entries=facts.effective_base_entries,
    )
    by_id = {item.replacement_id: item for item in issues}
    wanted = set(selected_ids)
    if not wanted <= set(by_id) or any(by_id[i].service_date != facts.service_date for i in wanted):
        raise ParentReplacementReconciliationError("Restore selection contains an unaffected or other-date record")
    if any("TARGET_IDENTITY_CHANGED" in by_id[i].reasons for i in wanted):
        raise ParentReplacementReconciliationError("Changed target identity requires separate lifecycle reconciliation")
    # Read the ENTIRE history; the new plan is not allowed to lose any other date.
    before = read_daily_replacement_fact_rows(checkpoint.checkpoint_path, include_restored=True)
    expected_active = build_daily_replacement_fact_rows(facts.replacements, sessions=facts.sessions)
    actual_active = tuple(row for row in before if row.is_active and row.replacement_date == facts.service_date)
    if {r.replacement_id: r for r in actual_active} != {r.replacement_id: r for r in expected_active}:
        raise ParentReplacementReconciliationError("Active replacement history differs from verified preflight")
    if not wanted <= {r.replacement_id for r in actual_active}:
        raise ParentReplacementReconciliationError("Selected replacement is no longer active")
    after = tuple(replace(row, status=RESTORED_STATUS) if row.replacement_id in wanted else row
                  for row in before)
    retained = tuple(r for r in facts.replacements if r.replacement_id not in wanted)
    _require_checkpoint(checkpoint)
    return ParentReplacementRestorePlan(
        checkpoint.operation.operation_id, facts.service_date, checkpoint.checkpoint_sha256,
        checkpoint.snapshot_sha256, selected_ids, issues, before, after, retained,
    )


@dataclass(frozen=True)
class ParentRestoredProjectionExpectations:
    """Independent post-restore expectations; not a refreshed live workbook."""
    operation_id: str
    service_date: date
    source_checkpoint_sha256: str
    states: tuple = field(repr=False)
    therapist_grid: TherapistDailyExpectedGrid = field(repr=False)
    changed_therapist_cells: tuple[str, ...]
    pending_target_ids: tuple[str, ...] = field(repr=False)


def build_parent_restored_projection_expectations(checkpoint, *, plan):
    """Recompute all daily states and complete grid from retained assignments.

    The exact old layout is used only for mapping. Expected facts come from
    the earlier verified source plus the selected restore plan, never the
    newly mutated workbook. A later owner must materialize/verify MASTER
    and therapist views before invoking the next replacement solver.
    """
    if type(plan) is not ParentReplacementRestorePlan:
        raise ParentReplacementReconciliationError("Exact parent restore plan required")
    if prepare_parent_replacement_restore(checkpoint, selected_ids=plan.selected_ids) != plan:
        raise ParentReplacementReconciliationError("Stale parent restore plan")
    facts = _require_checkpoint(checkpoint)
    states = tuple(build_daily_session_states(
        facts.sessions, absences=facts.daily_input.absences,
        cancellations=facts.daily_input.cancellations, replacements=plan.retained_assignments,
        target_date=facts.service_date,
    ))
    _, labels = _provider_roster(facts.settings, facts.students)
    old_grid = facts.expected_therapist_grid
    grid = build_therapist_daily_expected_grid(
        checkpoint.checkpoint_path, service_date=facts.service_date,
        expected_provider_headers=old_grid.provider_headers,
        base_entries=facts.effective_base_entries, sessions=facts.sessions,
        states=states, patients=facts.patients, students=facts.students,
        provider_labels=labels,
    )
    _validate_shared_slot_approvals(
        grid.expected_assignments, facts.approved_shared_memberships,
        service_date=facts.service_date,
    )
    old_values = {item.cell: item.value for item in old_grid.cells}
    new_values = {item.cell: item.value for item in grid.cells}
    if (len(old_values) != 126 or set(old_values) != set(new_values)
            or grid.source_workbook_sha256 != plan.checkpoint_sha256):
        raise ParentReplacementReconciliationError("Post-restore grid scope differs")
    changed = tuple(sorted(cell for cell in old_values if old_values[cell] != new_values[cell]))
    _require_checkpoint(checkpoint)
    return ParentRestoredProjectionExpectations(
        plan.operation_id, plan.service_date, plan.checkpoint_sha256, states, grid,
        changed, tuple(state.session_id for state in states
                       if state.status == DailySessionStatus.THERAPIST_ABSENT),
    )


def _native_literal(ws, row, col):
    cell = ws.Cells(row, col)
    if bool(cell.HasFormula):
        raise ParentReplacementReconciliationError("Formula in replacement history")
    if str(cell.Text) in {"#VALUE!", "#REF!", "#N/A", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}:
        raise ParentReplacementReconciliationError("Excel error in replacement history")
    return cell.Value2


def _read_native_history(ws):
    """Return both row numbers/raw literals and existing canonical row semantics."""
    if str(ws.Name) != SHEET_NAME or int(ws.Visible) != 2 or not bool(ws.ProtectContents):
        raise ParentReplacementReconciliationError("Replacement sheet must stay protected and veryHidden")
    if tuple(_native_literal(ws, 1, col) for col in range(1, 11)) != HEADERS:
        raise ParentReplacementReconciliationError("Replacement history headers changed")
    last_row = max(int(ws.Cells(ws.Rows.Count, col).End(-4162).Row) for col in range(1, 11))
    if last_row > 10000:
        raise ParentReplacementReconciliationError("Replacement history exceeds verified bounds")
    raw, canonical = [], []
    def text(value):
        return str(value or "").strip()
    for row in range(2, last_row + 1):
        values = tuple(_native_literal(ws, row, col) for col in range(1, 11))
        raw.append((row, values))
        if not any(value is not None and text(value) for value in values):
            continue
        if any(type(values[i]) is not str or not text(values[i]) for i in (0, 1, 2, 3, 4, 8, 9)):
            raise ParentReplacementReconciliationError("Malformed native replacement identity")
        status = text(values[9]).upper()
        if status not in {ACTIVE_STATUS, RESTORED_STATUS}:
            raise ParentReplacementReconciliationError("Unknown native replacement status")
        canonical.append(DailyReplacementFactRow(
            text(values[0]), text(values[1]), text(values[2]), text(values[3]), text(values[4]),
            _parse_date(values[5], row=row), _parse_time(values[6], row=row),
            text(values[7]) or None, _provider_kind(values[8], row=row), status,
        ))
    return tuple(raw), tuple(canonical)


def stage_parent_replacement_restore(workbook, *, checkpoint, plan: ParentReplacementRestorePlan):
    """Mark exactly selected rows RESTORED on the parent's already-open workbook.

    A future authenticated transaction owner must authorize the selection before
    calling this noninstalled component. No nested Save, local rollback, or
    success/phase marker. On partial failure the parent owns full recovery.
    """
    try:
        if type(plan) is not ParentReplacementRestorePlan:
            raise ParentReplacementReconciliationError("Exact parent restore plan required")
        if prepare_parent_replacement_restore(checkpoint, selected_ids=plan.selected_ids) != plan:
            raise ParentReplacementReconciliationError("Stale parent restore plan")
        live = Path(str(workbook.FullName)).resolve(strict=True)
        if (bool(workbook.ReadOnly) or bool(workbook.Saved)
                or live.samefile(checkpoint.prepared_snapshot)
                or live.samefile(checkpoint.checkpoint_path)
                or file_sha256(live) != plan.snapshot_sha256):
            raise ParentReplacementReconciliationError("Writable parent staged workbook required")
        journal = workbook.Worksheets(JOURNAL_SHEET)
        if (not bool(journal.ProtectContents) or int(journal.Visible) != 2
                or read_native_journal_rows(journal) != checkpoint.prior_rows):
            raise ParentReplacementReconciliationError("Live journal changed")
        daily = workbook.Worksheets("DAILY_INPUT")
        if _parse_date(_native_literal(daily, 2, 2), row=2) != plan.service_date:
            raise ParentReplacementReconciliationError("Live selected date changed")
        ws = workbook.Worksheets(SHEET_NAME)
        raw_before, before = _read_native_history(ws)
        if before != plan.before_rows:
            raise ParentReplacementReconciliationError("Live replacement history changed")
        wanted = set(plan.selected_ids)
        selected_rows = tuple(row for row, values in raw_before if values[0] in wanted)
        if len(selected_rows) != len(wanted):
            raise ParentReplacementReconciliationError("Live restore identity mismatch")
        expected_raw = tuple(
            (row, (*values[:9], RESTORED_STATUS)) if row in selected_rows else (row, values)
            for row, values in raw_before
        )
        app = workbook.Application
        events, updating = app.EnableEvents, app.ScreenUpdating
        try:
            app.EnableEvents = False
            app.ScreenUpdating = False
            ws.Unprotect()
            # Reuse the exact existing native-accepted status-only worker
            # (6 Dec ownership probe), not the legacy standalone save/restore.
            # The surrounding full-history/date guards are parent-specific.
            from tools.restore_daily_replacement_facts import _RestoreOutputBackend
            worker = _RestoreOutputBackend(
                target_date=plan.service_date, statistics=(),
                replacement_ids=plan.selected_ids, master_projection=(),
            )
            worker._mark_replacement_fact_rows(workbook)
            ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
        finally:
            # Even a partially failed stage must not leave the fact sheet exposed.
            try:
                if not bool(ws.ProtectContents):
                    ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
            finally:
                app.ScreenUpdating = updating
                app.EnableEvents = events
        if _read_native_history(ws) != (expected_raw, plan.after_rows):
            raise ParentReplacementReconciliationError("Selective restore native readback differs")
        if (bool(workbook.Saved) or bool(workbook.ReadOnly)
                or Path(str(workbook.FullName)).resolve(strict=True) != live
                or file_sha256(live) != plan.snapshot_sha256
                or read_native_journal_rows(journal) != checkpoint.prior_rows):
            raise ParentReplacementReconciliationError("Parent source changed during selective restoration")
        _require_checkpoint(checkpoint)
        return plan.retained_assignments
    except ParentReplacementReconciliationError:
        raise
    except Exception:
        raise ParentReplacementReconciliationError("Selective parent restore failed; preserve recovery evidence") from None
