import inspect

from tools import prepare_global_replacements_in_place as module


def test_global_replacement_preparation_is_read_only_and_uses_authoritative_solver():
    source = inspect.getsource(module.prepare_global_replacements_payload)

    assert "assert_application_contract(source)" in source
    assert "build_therapist_absence_replacement_queue" in source
    assert "build_global_replacement_assignments" in source
    assert "build_double_booking_review_items" in source
    assert "build_daily_replacement_fact_rows" in source
    assert "file_sha256(source)" in source

    assert "apply_write_plan_to_copy" not in source
    assert "Workbooks.Open" not in source
    assert "shutil.copy" not in source


def test_global_replacement_payload_preserves_explicit_double_booking_review():
    source = inspect.getsource(module.prepare_global_replacements_payload)

    assert 'mode = "review_required"' in source
    assert "reviewable = tuple(item for item in review_items if item.has_options)" in source
    assert '"review_required": bool(reviewable)' in source
    assert "build_unresolved_suspensions" in source


def test_resolved_global_replacement_plan_updates_therapist_and_master_views():
    source = inspect.getsource(module.prepare_global_replacements_payload)

    assert "build_patient_centric_preview_plan" in source
    assert "compose_outpatient_daily_plan" in source
    assert "build_master_daily_overlay_plan" in source
    assert "compose_master_daily_overlay" in source
    assert "validate_write_plan(plan)" in source
    assert 'lines.append(_patch_line(patch))' in source


def test_global_payload_contains_replacement_and_suspension_records():
    source = inspect.getsource(module.prepare_global_replacements_payload)

    assert '"REPLACEMENT"' in source
    assert '"SUSPENSION"' in source
    assert "row.provider_kind.value" in source
    assert "SUSPENSION_STATUS" in source
    assert "SUSPENSION_REASON" in source


# The new parent-only route uses the exact verified, date-effective snapshot.
# Legacy callers and the existing solver's ranking/policy remain unchanged.
from dataclasses import replace
from datetime import date, time
from types import SimpleNamespace

import pytest

from rehab_core.models import AbsenceKind, BaseScheduleEntry, DailyAbsence, Patient, ReplacementAssignment, Session
from rehab_excel.daily_input_journal import append_operation_journal
from rehab_excel.daily_input_operation import DailyInputOperation
from rehab_excel.daily_input_projection_preflight import DailyInputProjectionPreflight
from rehab_excel.daily_input_projection_preflight_native import DailyInputProjectionPreflightNativeReadback
from rehab_excel.daily_input_reader import DailyInputReadResult
from rehab_excel.daily_input_therapist_projection_expected import TherapistDailyExpectedGrid

DAY = date(2026, 12, 21)  # Monday
SESSION = Session("assignment:00000001@2026-12-21", "P1", "T1", DAY, time(8, 30), "ΦΘ")
ENTRY = BaseScheduleEntry("assignment:00000001", "P1", "ΦΘ", time(8, 30), "Δε", "T1")
COVER = ReplacementAssignment("R1", SESSION.session_id, "P1", "T1", "T2", DAY, time(9, 15))
ABSENCE = DailyAbsence(AbsenceKind.THERAPIST, "T1", DAY)
DAILY = DailyInputReadResult(DAY, (ABSENCE,), 1, 0)
PATIENT = Patient("P1", "FICTIONAL")


def _needs_review(entries=(ENTRY,), daily=DAILY):
    return module._existing_replacement_reconciliation_required(
        existing=(COVER,), session_by_id={SESSION.session_id: SESSION},
        daily=daily, base_entries=entries,
    )


def test_confirmed_cover_preserved_when_current_day_has_no_new_conflict():
    assert not _needs_review()
    # Other day's events must never invalidate this day's decision.
    another_day = BaseScheduleEntry("other", "P1", "Λογο", time(9, 15), "Τρ")
    assert not _needs_review((ENTRY, another_day))


@pytest.mark.parametrize("specialty", ["Εργο", "Λογο", "Ψυχ", "Ανακλινόμενο"])
def test_morning_change_to_other_specialty_requires_reconciliation(specialty):
    changed = BaseScheduleEntry("other", "P1", specialty, time(9, 0), "Δε")
    assert _needs_review((ENTRY, changed))


def test_new_replacement_provider_absence_or_original_return_requires_reconciliation():
    new_absence = DailyAbsence(AbsenceKind.THERAPIST, "T2", DAY)
    assert _needs_review(daily=replace(DAILY, absences=(ABSENCE, new_absence)))
    assert _needs_review(daily=replace(DAILY, absences=()))


@pytest.fixture
def parent_context(tmp_path, monkeypatch):
    prepared = tmp_path / "prepared.xlsm"
    stage = tmp_path / "stage.xlsm"
    prepared.write_bytes(b"prepared")
    stage.write_bytes(b"stage")
    digest = module.file_sha256(stage)
    op = DailyInputOperation("operation-1", "a" * 64, DAY.isoformat())
    rows = append_operation_journal((), op)
    facts = DailyInputProjectionPreflight(
        service_date=DAY, baseline_date=DAY, source_workbook_sha256=digest,
        patients=(PATIENT,), settings=SimpleNamespace(
            therapist_names=("T1", "T2"), standard_timeslots=(time(8, 30), time(9, 15))),
        stable_base_entries=(), effective_base_entries=(ENTRY,), recurring_changes=(),
        patient_exits=(), sessions=(SESSION,), daily_input=DAILY, replacements=(COVER,),
        states=(), students=(), expected_projection=(),
        expected_therapist_grid=TherapistDailyExpectedGrid(DAY, digest, (), (), (), 0),
        approved_shared_memberships=(),
    )
    native = DailyInputProjectionPreflightNativeReadback(
        facts, SimpleNamespace(workbook_sha256=digest), None)
    checkpoint = module.VerifiedParentInitialCheckpoint(
        prepared, module.file_sha256(prepared), stage, digest, op, rows, native)
    monkeypatch.setattr(module, "_target_date", lambda p: DAY)
    monkeypatch.setattr(module, "_read_journal", lambda p: rows)
    monkeypatch.setattr(module, "assert_application_contract", lambda p: SimpleNamespace(component_names=()))
    for name in ("read_unified_base_schedule", "read_daily_input", "read_daily_replacement_facts"):
        monkeypatch.setattr(module, name, lambda *a, **k: pytest.fail("Legacy source used"))
    for name in ("load_policy_book", "load_service_hours", "build_reclining_adjacency_penalty",
                 "build_service_id_by_session", "read_daily_replacement_fact_rows"):
        monkeypatch.setattr(module, name, lambda *a, **k: ())
    return checkpoint


def test_parent_planner_uses_effective_facts_and_binds_existing_valid_proposal(parent_context, monkeypatch):
    cp = parent_context
    def queue(**kw):
        assert kw["base_entries"] == (ENTRY,)
        assert kw["sessions"] == (SESSION,)
        assert kw["replacements"] == (COVER,)
        return SimpleNamespace(items=())
    monkeypatch.setattr(module, "build_therapist_absence_replacement_queue", queue)
    payload = cp.checkpoint_path.parent / "plan.txt"
    response = module.prepare_global_replacements_payload(cp.checkpoint_path, payload, parent_checkpoint=cp)
    assert response["mode"] == "already_resolved"
    module.require_current_parent_plan(response, payload, cp)
    assert response["parent_plan_only"] is True
    assert response["operation_id"] == cp.operation.operation_id
    assert response["checkpoint_sha256"] == cp.checkpoint_sha256
    assert cp.checkpoint_path.read_bytes() == b"stage"
    with pytest.raises(module.GlobalReplacementPreparationError, match="new artifact"):
        module.prepare_global_replacements_payload(cp.checkpoint_path, payload, parent_checkpoint=cp)
    payload.write_bytes(b"tampered")
    with pytest.raises(module.GlobalReplacementPreparationError, match="Stale"):
        module.require_current_parent_plan(response, payload, cp)


def test_parent_planner_refuses_changed_source_before_queue(parent_context, monkeypatch):
    cp = parent_context
    cp.checkpoint_path.write_bytes(b"changed")
    payload = cp.checkpoint_path.parent / "plan.txt"
    monkeypatch.setattr(module, "build_therapist_absence_replacement_queue",
                        lambda **kw: pytest.fail("Stale checkpoint used"))
    with pytest.raises(module.GlobalReplacementPreparationError, match="digest mismatch"):
        module.prepare_global_replacements_payload(cp.checkpoint_path, payload, parent_checkpoint=cp)
    assert not payload.exists()


def test_parent_planner_withholds_payload_on_new_cross_specialty_conflict(parent_context, monkeypatch):
    cp = parent_context
    facts = replace(cp.readback.preflight, effective_base_entries=(
        ENTRY, BaseScheduleEntry("other", "P1", "Ψυχ", time(9, 0), "Δε")))
    cp = replace(cp, readback=replace(cp.readback, preflight=facts))
    payload = cp.checkpoint_path.parent / "plan.txt"
    monkeypatch.setattr(module, "build_therapist_absence_replacement_queue",
                        lambda **kw: pytest.fail("Conflicting replacement carried forward"))
    with pytest.raises(module.ParentReplacementReconciliationRequired, match="coordinated reconciliation") as error:
        module.prepare_global_replacements_payload(cp.checkpoint_path, payload, parent_checkpoint=cp)
    assert [item.replacement_id for item in error.value.issues] == [COVER.replacement_id]
    assert error.value.issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",)
    assert not payload.exists()


def test_parent_handoff_connects_capture_and_planning_without_new_save(parent_context, monkeypatch):
    cp = parent_context
    calls = []
    def capture(*args, **kwargs):
        calls.append((args, kwargs))
        return cp
    monkeypatch.setattr(module, "capture_parent_initial_checkpoint", capture)
    monkeypatch.setattr(module, "build_therapist_absence_replacement_queue",
                        lambda **kw: SimpleNamespace(items=()))
    live = object()
    handoff = module.capture_and_prepare_parent_replacements(live, cp.prepared_snapshot,
        cp.checkpoint_path.parent, operation=cp.operation)
    assert calls == [((live, cp.prepared_snapshot, cp.checkpoint_path.parent), {"operation": cp.operation})]
    assert handoff.checkpoint == cp
    report = module.json.loads(handoff.response_path.read_text(encoding="utf-8-sig"))
    module.require_current_parent_plan(report, handoff.payload_path, cp)
    assert report["mode"] == "already_resolved"


from rehab_excel import daily_input_parent_replacement_reconciliation as reconcile
from rehab_excel.daily_replacement_facts import (
    ACTIVE_STATUS, RESTORED_STATUS, HEADERS, SHEET_NAME,
    build_daily_replacement_fact_rows,
)


@pytest.fixture
def reconcile_context(parent_context, monkeypatch):
    cp = parent_context
    second = Session("assignment:00000002@2026-12-21", "P2", "T1", DAY, time(10, 0), "ΦΘ")
    second_entry = BaseScheduleEntry("assignment:00000002", "P2", "ΦΘ", time(10, 0), "Δε", "T1")
    second_cover = ReplacementAssignment("R2", second.session_id, "P2", "T1", "T2", DAY, time(10, 0))
    facts = replace(cp.readback.preflight, sessions=(SESSION, second), replacements=(COVER, second_cover),
                    effective_base_entries=(ENTRY, second_entry,
                        BaseScheduleEntry("other", "P1", "Ψυχ", time(9, 0), "Δε")))
    cp = replace(cp, readback=replace(cp.readback, preflight=facts))
    rows = build_daily_replacement_fact_rows(facts.replacements, sessions=facts.sessions)
    old = replace(rows[0], replacement_id="R0", status=RESTORED_STATUS)
    tomorrow = replace(rows[0], replacement_id="R3", replacement_date=date(2026, 12, 22),
                       target_session_id="assignment:00000001@2026-12-22")
    history = (old, *rows, tomorrow)
    monkeypatch.setattr(reconcile, "_read_journal", lambda p: cp.prior_rows)
    monkeypatch.setattr(reconcile, "read_daily_replacement_fact_rows", lambda p, **kw: history)
    monkeypatch.setattr(reconcile, "read_native_journal_rows", lambda ws: cp.prior_rows)
    return cp, history


def test_selective_restore_plan_preserves_other_day_and_valid_decisions(reconcile_context):
    cp, history = reconcile_context
    plan = reconcile.prepare_parent_replacement_restore(cp, selected_ids=("R1",))
    assert tuple(row.status for row in plan.after_rows) == (
        RESTORED_STATUS, RESTORED_STATUS, ACTIVE_STATUS, ACTIVE_STATUS)
    assert plan.before_rows == history
    assert plan.after_rows[0] == history[0]
    assert plan.after_rows[2:] == history[2:]
    assert tuple(r.replacement_id for r in plan.retained_assignments) == ("R2",)
    assert plan.issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",)


@pytest.mark.parametrize("selection", [(), ("R1", "R1"), ("R2",), ("R3",), ("R0",)])
def test_restore_selection_rejects_duplicate_unaffected_or_other_day(reconcile_context, selection):
    cp, _ = reconcile_context
    with pytest.raises(reconcile.ParentReplacementReconciliationError):
        reconcile.prepare_parent_replacement_restore(cp, selected_ids=selection)


class _Cell:
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col
    @property
    def Value2(self):
        return self.sheet.values.get((self.row, self.col))
    @Value2.setter
    def Value2(self, value):
        assert not self.sheet.ProtectContents
        self.sheet.writes.append((self.row, self.col, value))
        self.sheet.values[self.row, self.col] = value
    Value = Value2
    @property
    def Text(self):
        return str(self.Value2 or "")
    @property
    def HasFormula(self):
        return False
    def End(self, direction):
        assert direction == -4162
        return SimpleNamespace(Row=max((r for (r, c), v in self.sheet.values.items()
                                       if c == self.col and v is not None), default=1))


class _Sheet:
    def __init__(self, name, values):
        self.Name = name
        self.values = values
        self.Rows = SimpleNamespace(Count=10000)
        self.ProtectContents = True
        self.Visible = 2
        self.writes = []
    def Cells(self, row, col):
        return _Cell(self, row, col)
    @property
    def UsedRange(self):
        last = max((row for (row, col), value in self.values.items() if value is not None), default=1)
        return SimpleNamespace(Rows=SimpleNamespace(Count=last))
    def Unprotect(self):
        self.ProtectContents = False
    def Protect(self, **kw):
        self.ProtectContents = True


def _live_workbook(cp, history):
    path = cp.checkpoint_path.parent / "live.xlsm"
    path.write_bytes(cp.prepared_snapshot.read_bytes())
    cells = {(1, c): v for c, v in enumerate(HEADERS, 1)}
    for r, fact in enumerate(history, 2):
        values = (fact.replacement_id, fact.target_session_id, fact.patient_id,
                  fact.original_therapist_id, fact.replacement_therapist_id,
                  fact.replacement_date.isoformat(), fact.replacement_time.strftime("%H:%M"),
                  fact.reason, fact.provider_kind.value, fact.status)
        cells.update({(r, c): v for c, v in enumerate(values, 1)})
    sheet = _Sheet(SHEET_NAME, cells)
    daily = _Sheet("DAILY_INPUT", {(2, 2): DAY.isoformat()})
    journal = _Sheet(reconcile.JOURNAL_SHEET, {})
    class Workbook:
        FullName = str(path)
        ReadOnly = False
        Saved = False
        Application = SimpleNamespace(EnableEvents=True, ScreenUpdating=True)
        def Worksheets(self, name):
            return {SHEET_NAME: sheet, "DAILY_INPUT": daily, reconcile.JOURNAL_SHEET: journal}[name]
        def Save(self):
            pytest.fail("nested Save")
        def SaveCopyAs(self, path):
            pytest.fail("nested SaveCopyAs")
    return Workbook(), sheet, daily


def test_native_stage_changes_only_selected_status_cell_and_retains_all_history(reconcile_context):
    cp, history = reconcile_context
    plan = reconcile.prepare_parent_replacement_restore(cp, selected_ids=("R1",))
    workbook, sheet, _ = _live_workbook(cp, history)
    before = sheet.values.copy()
    retained = reconcile.stage_parent_replacement_restore(workbook, checkpoint=cp, plan=plan)
    expected = before | {(3, 10): RESTORED_STATUS}
    assert sheet.values == expected
    assert sheet.writes == [(3, 10, RESTORED_STATUS)]
    assert sheet.ProtectContents and sheet.Visible == 2
    assert workbook.Application.EnableEvents and workbook.Application.ScreenUpdating
    assert retained == plan.retained_assignments
    assert cp.prepared_snapshot.read_bytes() == b"prepared"
    assert cp.checkpoint_path.read_bytes() == b"stage"


@pytest.mark.parametrize("drift", ["other_date", "other_row", "stale_checkpoint"])
def test_native_stage_rejects_any_live_or_source_drift_before_writes(reconcile_context, drift):
    cp, history = reconcile_context
    plan = reconcile.prepare_parent_replacement_restore(cp, selected_ids=("R1",))
    workbook, sheet, daily = _live_workbook(cp, history)
    if drift == "other_date":
        daily.values[2, 2] = "2026-12-22"
    elif drift == "other_row":
        sheet.values[5, 5] = "DIFFERENT"
    else:
        cp.checkpoint_path.write_bytes(b"changed")
    with pytest.raises(reconcile.ParentReplacementReconciliationError):
        reconcile.stage_parent_replacement_restore(workbook, checkpoint=cp, plan=plan)
    assert not sheet.writes
    assert sheet.ProtectContents


def test_reconciliation_recomputes_pending_target_and_empty_old_destination(reconcile_context, monkeypatch):
    from rehab_excel.daily_input_therapist_projection_native import TherapistDailyCellExpectation
    from rehab_core.daily_state import DailySessionStatus
    cp, _ = reconcile_context
    cells = tuple(TherapistDailyCellExpectation(f"{chr(ord('B') + c)}{r}",
                         "old cover" if (r, c) == (3, 1) else None)
                  for r in (*range(2, 9), *range(12, 19)) for c in range(9))
    old_grid = replace(cp.readback.preflight.expected_therapist_grid, cells=cells)
    cp = replace(cp, readback=replace(cp.readback, preflight=replace(
        cp.readback.preflight, expected_therapist_grid=old_grid)))
    plan = reconcile.prepare_parent_replacement_restore(cp, selected_ids=("R1",))
    new_grid = replace(old_grid, cells=tuple(replace(c, value=None) for c in cells))
    monkeypatch.setattr(reconcile, "_provider_roster", lambda *a: (set(), {}))
    monkeypatch.setattr(reconcile, "_validate_shared_slot_approvals", lambda *a, **k: None)
    def build_grid(path, **kw):
        assert path == cp.checkpoint_path
        assert kw["service_date"] == DAY
        statuses = {state.session_id: state.status for state in kw["states"]}
        assert statuses == {SESSION.session_id: DailySessionStatus.THERAPIST_ABSENT,
                            cp.readback.preflight.sessions[1].session_id: DailySessionStatus.REPLACED}
        return new_grid
    monkeypatch.setattr(reconcile, "build_therapist_daily_expected_grid", build_grid)
    expected = reconcile.build_parent_restored_projection_expectations(cp, plan=plan)
    assert expected.pending_target_ids == (SESSION.session_id,)
    assert expected.changed_therapist_cells == ("C3",)
    assert expected.therapist_grid == new_grid


def test_reconcile_and_replan_uses_only_refreshed_verified_checkpoint(reconcile_context, monkeypatch):
    from rehab_excel import daily_input_parent_restore_views as restore_views

    cp, _ = reconcile_context
    plan = reconcile.prepare_parent_replacement_restore(cp, selected_ids=("R1",))
    views = object()
    refreshed = object()
    result = object()
    live = object()
    calls = []

    def prepare(checkpoint, *, plan):
        assert checkpoint is cp and plan.selected_ids == ("R1",)
        calls.append("prepare")
        return views
    def stage(workbook, *, checkpoint, plan, views):
        assert workbook is live and checkpoint is cp and views is not None
        calls.append("stage")
    def capture(workbook, *, checkpoint, plan, views, evidence_root, **kw):
        assert workbook is live and checkpoint is cp and plan.selected_ids == ("R1",)
        assert evidence_root == cp.checkpoint_path.parent
        calls.append("capture")
        return refreshed
    def replan(checkpoint):
        assert checkpoint is refreshed
        calls.append("replan")
        return result

    monkeypatch.setattr(restore_views, "prepare_parent_restore_views", prepare)
    monkeypatch.setattr(restore_views, "stage_parent_restore_with_views", stage)
    monkeypatch.setattr(restore_views, "capture_parent_restored_checkpoint", capture)
    monkeypatch.setattr(module, "_prepare_verified_parent_handoff", replan)
    assert module.reconcile_and_replan_parent_replacements(
        live, checkpoint=cp, selected_ids=plan.selected_ids,
        evidence_root=cp.checkpoint_path.parent,
    ) is result
    assert calls == ["prepare", "stage", "capture", "replan"]

    def reject(*args, **kwargs):
        raise reconcile.ParentReplacementReconciliationError("checkpoint failed")
    monkeypatch.setattr(restore_views, "capture_parent_restored_checkpoint", reject)
    calls.clear()
    with pytest.raises(reconcile.ParentReplacementReconciliationError, match="checkpoint failed"):
        module.reconcile_and_replan_parent_replacements(
            live, checkpoint=cp, selected_ids=plan.selected_ids,
            evidence_root=cp.checkpoint_path.parent,
        )
    assert calls == ["prepare", "stage"]
