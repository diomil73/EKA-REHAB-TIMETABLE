"""Resume a preserved fictional restored witness without any Excel Save.
No production Apply, approval, replacement execution or phase transition.
"""
from __future__ import annotations

import argparse
from dataclasses import replace
from uuid import uuid4
from datetime import time
import json
from pathlib import Path
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools.build_fictional_open_day_application_native import TODAY, TOMORROW, PT, PATIENT
from tools.rehearse_fictional_refreshed_replacement_gate_native import COVER, require
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_journal import decode_operation_journal
from rehab_excel.daily_input_operation import DailyInputOperationPhase
from rehab_excel.daily_input_parent_initial_checkpoint import verify_parent_initial_checkpoint, _bind_same_initial_facts, VerifiedParentInitialCheckpoint
from rehab_excel.daily_input_parent_replacement_reconciliation import (
    collect_replacement_reconciliation_issues, prepare_parent_replacement_restore,
)
from rehab_excel.daily_input_parent_restore_views import prepare_parent_restore_views
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight
from rehab_excel.daily_input_projection_preflight_native import verify_daily_input_projection_preflight_native_readonly
from rehab_excel.daily_input_switch_vba_reconstruction import (
    _require_fictional_marker, _native_vba_inventory,
)
from rehab_excel.daily_replacement_facts import read_daily_replacement_fact_rows
from rehab_excel.package_probe import WorkbookPackageProbe


from tools.fictional_restored_package import verify_package, write_reconstructed
from tools.prepare_global_replacements_in_place import _prepare_verified_parent_handoff, require_current_parent_plan
from tools.rehearse_fictional_refreshed_replacement_gate_native import OLD_TIME
from rehab_core.daily_state import DailySessionStatus
from rehab_core.patient_schedule import validate_daily_replacement_patient_slot
from rehab_excel.application_contract import assert_application_contract

def run(folder, output):
    previews = (ROOT / "Excel" / "previews").resolve()
    require(folder.is_dir() and not folder.is_symlink() and folder.resolve().parent == previews
        and folder.name.startswith("DIOMIL_SYNTHETIC_REPLAN_"), "isolated_stopped_replan_required")
    folder = folder.resolve()
    snapshot, source, live = (folder / name for name in
        ("fictional-prepared.xlsm", "fictional-initial-checkpoint.xlsm", "fictional-live.xlsm"))
    candidates = tuple(folder.glob("restored-checkpoint-*/restored-staged.xlsm"))
    require(len(candidates) == 1 and not candidates[0].parent.is_symlink(), "one_preserved_restore_witness_required")
    witness = candidates[0]
    paths = (snapshot, source, live, witness)
    for path in paths:
        require(path.is_file() and not path.is_symlink(), "missing_fictional_evidence")
        _require_fictional_marker(path)
    hashes = {p: file_sha256(p) for p in paths}
    require(hashes[snapshot] == hashes[source] == hashes[live]
        and not (witness.parent / "replacement-plan.tsv").exists()
        and not (witness.parent / "replacement-response.json").exists(), "unexpected_live_or_solver_evidence")
    try:
        resume(snapshot, source, witness, hashes, output)
    finally:
        require(all(file_sha256(p) == digest for p, digest in hashes.items()), "preserved_evidence_changed")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")


def resume(snapshot, source, witness, hashes, output):
    print("STAGE=VERIFY_PRESERVED_INITIAL_CHECKPOINT", flush=True)
    journal = decode_operation_journal(_read_journal(snapshot))
    require(len(journal) == 1 and journal[0].phase == DailyInputOperationPhase.PREPARED
        and journal[0].service_date == TODAY.isoformat(), "fictional_prepared_state")
    checkpoint = verify_parent_initial_checkpoint(snapshot, source, operation=journal[0],
        expected_snapshot_sha256=hashes[snapshot], baseline_date=TODAY,
        allow_reconciliation_pending=True)
    facts = checkpoint.readback.preflight
    require(len(facts.patients) == 1 and facts.patients[0].patient_id == "DEMO-P1"
        and facts.patients[0].display_name == PATIENT
        and facts.settings.therapist_names == (PT, COVER), "fictional_seed_identity")
    issues = collect_replacement_reconciliation_issues(existing=facts.replacements,
        session_by_id={s.session_id:s for s in facts.sessions}, daily=facts.daily_input,
        base_entries=facts.effective_base_entries)
    require(len(issues) == 1 and issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",),
        "exact_fictional_conflict")
    plan = prepare_parent_replacement_restore(checkpoint, selected_ids=(issues[0].replacement_id,))
    views = prepare_parent_restore_views(checkpoint, plan=plan)
    require(len(plan.before_rows) == 2 and
        tuple(r for r in plan.before_rows if r.replacement_date == TOMORROW) ==
        tuple(r for r in plan.after_rows if r.replacement_date == TOMORROW), "other_date_history")
    require(_read_journal(witness) == checkpoint.prior_rows
        and read_daily_replacement_fact_rows(witness, include_restored=True) == plan.after_rows,
        "restored_witness_history_mismatch")
    print("STAGE=EXACT_FICTIONAL_RESOURCE_AND_CELL_SCOPE", flush=True)
    master_before = {c.address: c for c in views.master_before}
    master_after = {c.address: c for c in views.master_after}
    require(set(master_before) == set(master_after), "master_scope_changed")
    fact_values = WorkbookPackageProbe(source).typed_cell_values("DAILY_REPLACEMENT_FACTS")
    selected = {("J" + address[1:]) for address, value in fact_values.items()
                if address.startswith("A") and address[1:].isdigit() and value in plan.selected_ids}
    require(len(selected) == len(plan.selected_ids), "selected_source_row_missing")
    approved = {
        "MASTER_SCHEDULE": {k for k in master_before if master_before[k] != master_after[k]},
        "THERAPIST_DAILY": {p.cell for p in views.therapist_plan.patches},
        "DAILY_REPLACEMENT_FACTS": selected,
    }
    old, new, protected = verify_package(source, witness, approved_cells=approved, omit_optional_chain=True)
    for path in (source, witness):
        assert_application_contract(path)
    inventory = _native_vba_inventory(source)
    require(bool(inventory) and inventory == _native_vba_inventory(witness), "native_vba_mismatch")
    require(all(file_sha256(p) == digest for p, digest in hashes.items()), "preserved_evidence_changed")
    output.mkdir(exist_ok=False)
    corrected = output / "fictional-restored-reconstructed.xlsm"
    write_reconstructed(old, new, protected, witness, corrected, omit_optional_chain=True)
    digest = file_sha256(corrected)
    _require_fictional_marker(corrected)
    assert_application_contract(corrected)
    require(inventory == _native_vba_inventory(corrected), "reconstructed_vba_mismatch")
    print("ORIGINAL_VBA_AND_DRAWING_EXACT=GREEN")
    print("OPTIONAL_CALCULATION_CHAIN_REMOVED_EXACT=GREEN")
    print("RESTORED_CELL_SCOPE=GREEN")
    print("STAGE=RECONSTRUCTED_NATIVE_READBACK", flush=True)
    require(_read_journal(corrected) == checkpoint.prior_rows
        and read_daily_replacement_fact_rows(corrected, include_restored=True) == plan.after_rows,
        "reconstructed_history_mismatch")
    earlier = replace(facts, replacements=plan.retained_assignments,
        states=views.expectations.states, expected_therapist_grid=views.expectations.therapist_grid,
        pending_reconciliation_clocks=())
    later = build_daily_input_projection_preflight(corrected, service_date=TODAY,
        baseline_date=TODAY, approved_shared_memberships=facts.approved_shared_memberships,
        allow_empty_day=facts.allow_empty_day, allow_reconciliation_pending=facts.allow_reconciliation_pending)
    rebound = _bind_same_initial_facts(earlier, later)
    require(rebound.source_workbook_sha256 == digest, "restored_corrected_digest")
    version = verify_native_excel_readonly(corrected, checkpoint.prior_rows)
    result = verify_daily_input_projection_preflight_native_readonly(corrected, preflight=rebound,
        expected_master_daily_cells=views.master_after)
    require(bool(version) and result.preflight == rebound and result.source_workbook_sha256 == digest,
        "restored_corrected_native_binding")
    require(file_sha256(corrected) == digest and all(file_sha256(p) == h for p, h in hashes.items()),
        "native_readback_evidence_changed")
    restored = VerifiedParentInitialCheckpoint(checkpoint.prepared_snapshot, checkpoint.snapshot_sha256,
        corrected, digest, checkpoint.operation, checkpoint.prior_rows, result)
    post = restored.readback.preflight
    require(not post.pending_reconciliation_clocks and not post.replacements
        and sum(s.status == DailySessionStatus.THERAPIST_ABSENT for s in post.states) == 1,
        "restored_pending_state")
    print("SELECTIVE_RESTORE_NATIVE=GREEN")
    print("OTHER_DATE_ACTIVE_COVER_PRESERVED=GREEN")
    print("REFRESHED_MASTER_AND_THERAPIST_NATIVE=GREEN")
    print("STAGE=FRESH_GLOBAL_SOLVER_PROPOSAL", flush=True)
    handoff = _prepare_verified_parent_handoff(restored)
    report = json.loads(handoff.response_path.read_text(encoding="utf-8-sig"))
    require_current_parent_plan(report, handoff.payload_path, restored)
    lines = [line.split("\t") for line in handoff.payload_path.read_text(encoding="utf-8-sig").splitlines()]
    proposals = [line for line in lines if line[0] == "REPLACEMENT"]
    require(report["normal_assignments"] == 1 and len(proposals) == 1, "expected_one_fictional_proposal")
    proposal = proposals[0]
    target = next(s for s in post.sessions if s.therapist_id == PT)
    require(proposal[1] not in {r.replacement_id for r in plan.before_rows}
        and proposal[2] == target.session_id and proposal[3] == target.patient_id
        and proposal[4] == PT and proposal[5] == COVER and proposal[6] == TODAY.isoformat(),
        "new_proposal_identity")
    clock = time.fromisoformat(proposal[7])
    require(clock != OLD_TIME, "stale_clock_reused")
    validate_daily_replacement_patient_slot(entries=post.effective_base_entries,
        target_session=target, replacement_time=clock)
    require(file_sha256(corrected) == digest and _read_journal(corrected) == checkpoint.prior_rows
        and decode_operation_journal(_read_journal(corrected)) == (checkpoint.operation,),
        "positive_journal_phase_forbidden_or_checkpoint_changed")
    print("FRESH_GLOBAL_SOLVER_PROPOSAL=GREEN")
    print("NEW_PROPOSED_CLOCK=" + clock.strftime("%H:%M"))
    print("STALE_CLOCK_NOT_REUSED=GREEN")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--stopped-output", type=Path, required=True)
    parser.add_argument("--confirm-fictional-only", action="store_true", required=True)
    args = parser.parse_args()
    output = ROOT / "Excel" / "previews" / ("DIOMIL_SYNTHETIC_REPLAN_" + uuid4().hex[:12])
    try:
        run(args.stopped_output, output)
    except Exception:
        traceback.print_exc()
        print("FICTIONAL_RESTORE_AND_REPLAN=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR=" + str(output))
        print("EXCEL_SAVE_REPEATED=NO")
        print("MACROS_EXECUTED=NO")
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("NEW_REPLACEMENT_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    print("FICTIONAL_RESTORE_AND_REPLAN=GREEN")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

