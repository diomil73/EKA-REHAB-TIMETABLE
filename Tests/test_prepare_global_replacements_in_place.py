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
    with pytest.raises(module.GlobalReplacementPreparationError, match="coordinated reconciliation"):
        module.prepare_global_replacements_payload(cp.checkpoint_path, payload, parent_checkpoint=cp)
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
