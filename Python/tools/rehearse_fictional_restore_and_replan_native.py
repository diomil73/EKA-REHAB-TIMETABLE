"""Continue the accepted fictional intraday refresh into actual restore + global replan.

Only the invented scenario chooses the flagged cover for removal. The real
parent workers, native independent readbacks and global solver are reused.
No production Apply, operator approval, replacement execution or promotion.
"""
from __future__ import annotations
import argparse
from datetime import time
import json
from pathlib import Path
from shutil import copyfile
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from openpyxl.utils.datetime import WINDOWS_EPOCH, MAC_EPOCH
from tools.build_fictional_open_day_application_native import TODAY, TOMORROW, PT, OT, PATIENT
from tools.rehearse_fictional_refreshed_replacement_gate_native import COVER, OLD_TIME, require, prepared
from tools.prepare_global_replacements_in_place import (
    ParentReplacementReconciliationRequired, prepare_global_replacements_payload,
    reconcile_and_replan_parent_replacements, require_current_parent_plan,
)
from rehab_core.daily_state import DailySessionStatus
from rehab_core.patient_schedule import validate_daily_replacement_patient_slot
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_draft_archive import _area
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_journal import decode_operation_journal
from rehab_excel.daily_input_journal_sheet import append_native_operation_revision
from rehab_excel.daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from rehab_excel.daily_input_parent_initial_checkpoint import verify_parent_initial_checkpoint, ParentInitialCheckpointError
from rehab_excel.daily_input_projection_preflight_native import verify_daily_input_projection_preflight_native_readonly
from rehab_excel.daily_input_parent_switch_storage import _write_literal
from rehab_excel.daily_input_parent_switch_views import _complete_grid_patches
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight, _provider_roster
from rehab_excel.daily_input_switch_candidate import _open_native
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_replacement_facts import read_daily_replacement_fact_rows
from rehab_excel.master_daily_projection import build_master_daily_cells
from rehab_excel.native_excel import Win32ComExcelBackend


def run(source, output):
    previews = (ROOT / "Excel" / "previews").resolve()
    require(source.is_file() and not source.is_symlink() and source.resolve().parent.parent == previews
        and source.parent.name.startswith("DIOMIL_SYNTHETIC_REFRESH_")
        and source.name == "fictional-covers-intraday-refresh.xlsm", "accepted_intraday_fixture_required")
    require(output.parent.resolve() == previews and not output.exists()
        and output.name.startswith("DIOMIL_SYNTHETIC_REPLAN_"), "fresh_evidence_required")
    source = source.resolve()
    _require_fictional_marker(source)
    assert_application_contract(source)
    original_hash = file_sha256(source)
    initial = prepared(source)
    require(not _read_journal(source)
        and len(initial.context.patients) == 1
        and initial.context.patients[0].patient_id == "DEMO-P1"
        and initial.context.patients[0].display_name == PATIENT
        and initial.context.therapist_names == (PT, COVER), "fictional_identity")
    issues = initial.outgoing_reconciliation_issues
    require(len(issues) == 1 and issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",)
        and not initial.incoming_reconciliation_issues
        and initial.context.outgoing.replacements[0].replacement_time == OLD_TIME, "accepted_refresh_conflict")
    prior_history = read_daily_replacement_fact_rows(source)
    require(len(prior_history) == 2 and all(r.is_active for r in prior_history), "two_active_fictional_covers")
    today_grid = initial.verified.outgoing.applied_grid
    wb = load_workbook(source, read_only=False, data_only=False, keep_vba=False)
    try:
        form = wb["DAILY_INPUT"]
        area = _area(form, "PY_THERAPISTS")
        patient_area = _area(form, "PY_PATIENTS")
    finally:
        wb.close()

    output.mkdir()
    layout = output / "fictional-layout-and-form.xlsm"
    snapshot = output / "fictional-prepared.xlsm"
    checkpoint_path = output / "fictional-initial-checkpoint.xlsm"
    live = output / "fictional-live.xlsm"
    copyfile(source, layout)
    print("STAGE=INITIALIZE_NATIVE_CURRENT_DAY_FIXTURE", flush=True)
    def stage_layout(book):
        # The earlier seed deliberately left the visible draft separate from
        # applied evidence. For this isolated parent rehearsal, load the
        # already verified applied input as the explicit test submission.
        form = book.Worksheets("DAILY_INPUT")
        epoch = MAC_EPOCH if bool(book.Date1904) else WINDOWS_EPOCH
        for bounds, rows in ((area, today_grid.therapist_rows), (patient_area, today_grid.patient_rows)):
            require(bounds[1] - bounds[0] + 1 == len(rows), "fixture_form_layout")
            for row, values in enumerate(rows, bounds[0]):
                for col, value in enumerate(values, 1):
                    _write_literal(form.Cells(row, col), value, epoch)
        grid = book.Worksheets("THERAPIST_DAILY")
        require(grid.Range("D1").Value2 is None, "fictional_cover_header_not_empty")
        protected = bool(grid.ProtectContents)
        if protected:
            grid.Unprotect()
        try:
            grid.Range("D1").Value2 = COVER
        finally:
            if protected:
                grid.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
        book.Save()
        require(bool(book.Saved), "layout_save")
    _open_native(layout, read_only=False, action=stage_layout)
    facts = build_daily_input_projection_preflight(layout, service_date=TODAY,
        baseline_date=TODAY, allow_reconciliation_pending=True)
    require(len(facts.pending_reconciliation_clocks) == 1
        and len(facts.replacements) == 1 and facts.replacements[0].replacement_id == issues[0].replacement_id,
        "exact_provisional_conflict")
    _, labels = _provider_roster(facts.settings, facts.students)
    patches = _complete_grid_patches(layout, day=initial.context.outgoing,
        states=facts.states, grid=facts.expected_therapist_grid, patients=facts.patients,
        students=facts.students, labels=labels)
    # Independently predict the effective recurring MASTER clock, before the
    # parent starts. The actual initial legacy stage retains source formulas.
    master_args = dict(service_date=TODAY, projection=facts.expected_projection,
        entries=facts.effective_base_entries, patients=facts.patients, provider_labels=labels)
    dated = build_master_daily_cells(layout, states=facts.states,
        stable_entries=facts.stable_base_entries, **master_args)
    ot_cell = next(cell for cell in dated if cell.column == 8)
    require(ot_cell.effective_recurring and ot_cell.literal.splitlines()[0] == "10:00"
        and ot_cell.literal.splitlines()[-1] == OT and not ot_cell.strike, "effective_master_OT")
    # Fixture-only PREPARED state; no positive journal phase is manufactured.
    operation = DailyInputOperation("fictional-replan-" + uuid4().hex,
        file_sha256(layout), TODAY.isoformat())
    copyfile(layout, snapshot)
    def stage_initial(book):
        backend = Win32ComExcelBackend()
        for patch in patches.patches:
            backend._apply_patch(book, patch)
        require(append_native_operation_revision(book, operation), "fixture_prepared_journal")
        book.Save()
        require(bool(book.Saved), "fixture_prepared_save")
    _open_native(snapshot, read_only=False, action=stage_initial)
    finish(source, output, snapshot, checkpoint_path, live, operation, original_hash,
           issues, prior_history, area, ot_cell)


def finish(source, output, snapshot, checkpoint_path, live, operation, original_hash,
           issues, prior_history, area, ot_cell):
    """Continue an independently prepared fictional snapshot without reinitializing."""
    require(not checkpoint_path.exists() and not live.exists(), "new_checkpoint_and_live_required")
    digest = file_sha256(snapshot)
    copyfile(snapshot, checkpoint_path)
    copyfile(snapshot, live)
    print("STAGE=VERIFY_NATIVE_INITIAL_CHECKPOINT", flush=True)
    try:
        checkpoint = verify_parent_initial_checkpoint(snapshot, checkpoint_path,
            operation=operation, expected_snapshot_sha256=digest, baseline_date=TODAY,
            allow_reconciliation_pending=True)
    except ParentInitialCheckpointError:
        # The parent wrapper intentionally suppresses underlying errors. On
        # failure collect a read-only diagnostic, not another native Save.
        print("STAGE=INITIAL_CHECKPOINT_FAILURE_READONLY_DIAGNOSTIC", flush=True)
        diagnostic = build_daily_input_projection_preflight(checkpoint_path,
            service_date=TODAY, baseline_date=TODAY, allow_reconciliation_pending=True)
        verify_daily_input_projection_preflight_native_readonly(checkpoint_path, preflight=diagnostic)
        raise
    require(checkpoint.readback.preflight.pending_reconciliation_clocks, "initial_conflict_missing")
    print("NATIVE_INITIAL_CHECKPOINT=GREEN", flush=True)

    stale = output / "stale-plan.tsv"
    try:
        prepare_global_replacements_payload(checkpoint_path, stale, parent_checkpoint=checkpoint)
    except ParentReplacementReconciliationRequired:
        require(not stale.exists(), "stale_payload_emitted")
    else:
        raise RuntimeError("stale_plan_not_rejected")
    print("STALE_GLOBAL_PROPOSAL_BLOCKED=GREEN", flush=True)

    print("STAGE=SELECTIVE_RESTORE_AND_GLOBAL_REPLAN", flush=True)
    def restore_and_replan(book):
        # Initial fixture checkpoint is already rendered. Re-stage the same
        # explicitly submitted form value in the live copy; actual restore
        # owns all subsequent mutations and must not Save the live workbook.
        form = book.Worksheets("DAILY_INPUT")
        cell = form.Cells(area[0], 1)
        require(cell.Value2 == PT, "fixture_form_provider")
        cell.Value2 = PT
        require(not bool(book.Saved), "parent_staged_fixture_required")
        handoff = reconcile_and_replan_parent_replacements(book,
            checkpoint=checkpoint, selected_ids=(issues[0].replacement_id,),
            evidence_root=output, fictional_exact_vba_reconstruction=True)
        require(not bool(book.Saved) and file_sha256(live) == digest, "nested_save")
        return handoff
    handoff = _open_native(live, read_only=False, action=restore_and_replan)
    restored = handoff.checkpoint
    require(restored.checkpoint_path != checkpoint_path
        and restored.checkpoint_sha256 != checkpoint.checkpoint_sha256, "fresh_restored_checkpoint")
    history = read_daily_replacement_fact_rows(restored.checkpoint_path)
    require(len(history) == len(prior_history)
        and tuple(r for r in history if r.replacement_date == TOMORROW)
            == tuple(r for r in prior_history if r.replacement_date == TOMORROW)
        and all(not r.is_active for r in history if r.replacement_date == TODAY), "selective_restore_history")
    post = restored.readback.preflight
    require(not post.pending_reconciliation_clocks and not post.replacements
        and sum(s.status == DailySessionStatus.THERAPIST_ABSENT for s in post.states) == 1,
        "restored_pending_state")
    report = json.loads(handoff.response_path.read_text(encoding="utf-8-sig"))
    require_current_parent_plan(report, handoff.payload_path, restored)
    lines = [line.split("\t") for line in handoff.payload_path.read_text(encoding="utf-8-sig").splitlines()]
    proposals = [line for line in lines if line[0] == "REPLACEMENT"]
    require(report["normal_assignments"] == 1 and len(proposals) == 1, "expected_one_fictional_proposal")
    proposal = proposals[0]
    target = next(s for s in post.sessions if s.therapist_id == PT)
    require(proposal[1] not in {r.replacement_id for r in prior_history}
        and proposal[2] == target.session_id and proposal[3] == target.patient_id
        and proposal[4] == PT and proposal[5] == COVER and proposal[6] == TODAY.isoformat(),
        "new_proposal_identity")
    clock = time.fromisoformat(proposal[7])
    require(clock != OLD_TIME, "stale_clock_reused")
    validate_daily_replacement_patient_slot(entries=post.effective_base_entries,
        target_session=target, replacement_time=clock)

    # Capture already ran the exact native MASTER and therapist contracts.
    # Check the particular changed specialty cell again, read-only, without
    # relying solely on counts or a generic projection success flag.
    saved_hash = file_sha256(restored.checkpoint_path)
    def read_master(book):
        cell = book.Worksheets("MASTER_SCHEDULE").Cells(ot_cell.row, ot_cell.column)
        require(not bool(cell.HasFormula) and cell.Value2 == ot_cell.literal,
            "refreshed_visible_MASTER_OT")
    _open_native(restored.checkpoint_path, read_only=True, action=read_master)
    require(file_sha256(restored.checkpoint_path) == saved_hash
        and file_sha256(source) == original_hash and file_sha256(snapshot) == digest
        and file_sha256(checkpoint_path) == digest and file_sha256(live) == digest,
        "preserved_evidence_changed")
    journal = decode_operation_journal(_read_journal(restored.checkpoint_path))
    require(journal == (operation,) and journal[0].phase == DailyInputOperationPhase.PREPARED,
        "positive_journal_phase_forbidden")
    print("SELECTIVE_RESTORE_NATIVE=GREEN")
    print("OTHER_DATE_ACTIVE_COVER_PRESERVED=GREEN")
    print("REFRESHED_MASTER_AND_THERAPIST_NATIVE=GREEN")
    print("FRESH_GLOBAL_SOLVER_PROPOSAL=GREEN")
    print("NEW_PROPOSED_CLOCK=" + clock.strftime("%H:%M"))
    print("STALE_CLOCK_NOT_REUSED=GREEN")
    print("NO_NESTED_SAVE=YES")
    print("FICTIONAL_RESTORE_AND_REPLAN=GREEN")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--intraday-fixture", type=Path, required=True)
    parser.add_argument("--confirm-fictional-only", action="store_true", required=True)
    args = parser.parse_args()
    output = ROOT / "Excel" / "previews" / ("DIOMIL_SYNTHETIC_REPLAN_" + uuid4().hex[:12])
    try:
        run(args.intraday_fixture, output)
    except Exception:
        print("FICTIONAL_RESTORE_AND_REPLAN=SAFETY_STOP")
        traceback.print_exc()
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR=" + str(output))
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("NEW_REPLACEMENT_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
