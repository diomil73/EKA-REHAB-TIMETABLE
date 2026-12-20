"""Apply the already verified one-cover proposal ONLY to a fictional copy.

Use canonical fact/state/projection workers and one parent native Save;
never enable macros, authorize a journal transition, or invoke production Apply.
"""
from __future__ import annotations
import argparse
from dataclasses import replace
from datetime import time
import json
from pathlib import Path
from shutil import copyfile
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools.build_fictional_open_day_application_native import TODAY, TOMORROW, PT, PATIENT
from tools.rehearse_fictional_refreshed_replacement_gate_native import COVER, OLD_TIME, require
from tools.prepare_global_replacements_in_place import require_current_parent_plan, _line, _patch_line
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly
from tools.fictional_applied_replacement_package import reconstruct_applied_witness
from rehab_core.models import ReplacementAssignment, ReplacementProviderKind
from rehab_core.daily_state import build_daily_session_states, DailySessionStatus
from rehab_core.patient_schedule import validate_daily_replacement_patient_slot
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_journal import decode_operation_journal, JOURNAL_SHEET
from rehab_excel.daily_input_journal_sheet import read_native_journal_rows
from rehab_excel.daily_input_operation import DailyInputOperationPhase
from rehab_excel.daily_input_parent_initial_checkpoint import VerifiedParentInitialCheckpoint, _bind_same_initial_facts
from rehab_excel.daily_input_parent_replacement_reconciliation import _read_native_history
from rehab_excel.daily_input_parent_restore_views import _require_live_grid
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight, _provider_roster
from rehab_excel.daily_input_projection_preflight_native import verify_daily_input_projection_preflight_native_readonly
from rehab_excel.daily_input_therapist_projection_expected import build_therapist_daily_expected_grid
from rehab_excel.daily_input_switch_candidate import _open_native
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_replacement_facts import (
    read_daily_replacement_fact_rows, build_daily_replacement_fact_rows, SHEET_NAME,
)
from rehab_excel.master_daily_overlay import build_master_daily_overlay_plan, compose_master_daily_overlay, _find_status_column
from rehab_excel.master_daily_projection import build_master_daily_cells, stage_master_daily_cells
from rehab_excel.patient_centric_preview import build_patient_centric_preview_plan
from rehab_excel.daily_preview_composer import compose_outpatient_daily_plan
from rehab_excel.native_excel import Win32ComExcelBackend
from rehab_excel.writeback import validate_write_plan


def read_one_proposal(payload, response, facts, history):
    lines = payload.read_text(encoding="utf-8-sig").splitlines()
    rows = [line.split("\t") for line in lines if line.startswith("REPLACEMENT\t")]
    require(response["mode"] == "resolved" and response["normal_assignments"] == 1
        and not response["review_required"] and response["suspensions"] == 0
        and len(rows) == 1 and len(rows[0]) == 11, "exact_one_normal_replacement")
    row = rows[0]
    target = next(s for s in facts.sessions if s.therapist_id == PT)
    clock = time.fromisoformat(row[7])
    require(row[1] not in {r.replacement_id for r in history}
        and row[2:7] == [target.session_id, target.patient_id, PT, COVER, TODAY.isoformat()]
        and clock != OLD_TIME and row[9:] == ["therapist", "ACTIVE"], "wrong_proposal_identity")
    validate_daily_replacement_patient_slot(entries=facts.effective_base_entries,
        target_session=target, replacement_time=clock)
    # This fixture has one exact canonical reason with no escaped characters.
    require(row[8] == "DAILY_INPUT global therapist absence plan", "unexpected_proposal_reason")
    assignment = ReplacementAssignment(row[1], row[2], row[3], row[4], row[5],
        TODAY, clock, row[8], ReplacementProviderKind.THERAPIST)
    fact = build_daily_replacement_fact_rows((assignment,), sessions=facts.sessions)[0]
    expected = _line("REPLACEMENT", (fact.replacement_id, fact.target_session_id, fact.patient_id,
        fact.original_therapist_id, fact.replacement_therapist_id, fact.replacement_date.isoformat(),
        fact.replacement_time.strftime("%H:%M"), fact.reason, fact.provider_kind.value, fact.status))
    require(lines[0] == expected, "noncanonical_replacement_record")
    return assignment, fact, lines[1:]


def stage_fact(book, prior, fact):
    """Fixture-only append of one canonical validated fact, no historical rewrite."""
    sheet = book.Worksheets(SHEET_NAME)
    raw, actual = _read_native_history(sheet)
    require(actual == prior and all(row[0] == index for index, row in enumerate(raw, 2))
            and len(raw) == len(prior), "native_prior_history")
    require(fact.replacement_id not in {r.replacement_id for r in prior}
            and fact.target_key not in {r.target_key for r in prior if r.is_active}, "duplicate_fact")
    row = len(raw) + 2
    values = (fact.replacement_id, fact.target_session_id, fact.patient_id,
        fact.original_therapist_id, fact.replacement_therapist_id, fact.replacement_date.isoformat(),
        fact.replacement_time.strftime("%H:%M"), fact.reason, fact.provider_kind.value, fact.status)
    sheet.Unprotect()
    try:
        for col, value in enumerate(values, 1):
            cell = sheet.Cells(row, col)
            require(cell.Value2 is None and not bool(cell.HasFormula), "append_target_not_empty")
            cell.NumberFormat = "@"
            cell.Value2 = value
    finally:
        sheet.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
    require(_read_native_history(sheet) == (raw + ((row, values),), prior + (fact,)),
            "native_append_readback")
    return row


def verify_final(source, *, expected, master, journal, history):
    require(_read_journal(source) == journal
        and read_daily_replacement_fact_rows(source, include_restored=True) == history, "saved_history_mismatch")
    later = build_daily_input_projection_preflight(source, service_date=TODAY, baseline_date=TODAY,
        approved_shared_memberships=expected.approved_shared_memberships,
        allow_empty_day=expected.allow_empty_day, allow_reconciliation_pending=expected.allow_reconciliation_pending)
    rebound = _bind_same_initial_facts(expected, later)
    digest = file_sha256(source)
    version = verify_native_excel_readonly(source, journal)
    result = verify_daily_input_projection_preflight_native_readonly(source, preflight=rebound,
        expected_master_daily_cells=master)
    require(bool(version) and result.preflight == rebound and result.source_workbook_sha256 == digest
        and file_sha256(source) == digest, "native_final_binding")
    return result


def run(folder, prior_folder, output, *, resume_output=None):
    previews = (ROOT / "Excel" / "previews").resolve()
    for raw in (folder, prior_folder):
        require(raw.is_dir() and not raw.is_symlink() and raw.resolve().parent == previews
            and raw.name.startswith("DIOMIL_SYNTHETIC_REPLAN_"), "isolated_replan_evidence_required")
    folder, prior_folder = folder.resolve(), prior_folder.resolve()
    require(folder != prior_folder and output.parent.resolve() == previews and not output.exists(),
            "distinct_output_required")
    source = folder / "fictional-restored-reconstructed.xlsm"
    payload, response_path = folder / "replacement-plan.tsv", folder / "replacement-response.json"
    snapshot = prior_folder / "fictional-prepared.xlsm"
    paths = (source, payload, response_path, snapshot)
    preserved = None
    if resume_output is not None:
        raw = Path(resume_output)
        require(raw.is_dir() and not raw.is_symlink() and raw.resolve().parent == previews
            and raw.name.startswith("DIOMIL_SYNTHETIC_REPLACEMENT_") and raw.resolve() != output,
            "isolated_stopped_replacement_required")
        preserved = raw.resolve() / "fictional-applied-native-witness.xlsm"
        require(not (raw.resolve() / "fictional-applied-reconstructed.xlsm").exists(),
                "unexpected_existing_reconstructed_output")
        paths += (preserved,)
    for path in paths:
        require(path.is_file() and not path.is_symlink(), "missing_evidence")
    for path in (source, snapshot) + ((preserved,) if preserved is not None else ()):
        _require_fictional_marker(path)
    hashes = {p: file_sha256(p) for p in paths}
    try:
        apply(source, payload, response_path, snapshot, hashes, output, preserved=preserved)
    finally:
        require(all(file_sha256(p) == h for p, h in hashes.items()), "original_evidence_changed")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")


def apply(source, payload, response_path, snapshot, hashes, output, *, preserved=None):
    print("STAGE=BIND_PRESERVED_PROPOSAL", flush=True)
    response = json.loads(response_path.read_text(encoding="utf-8-sig"))
    journal = _read_journal(source)
    operations = decode_operation_journal(journal)
    require(len(operations) == 1 and operations[0].phase == DailyInputOperationPhase.PREPARED
        and operations[0].service_date == TODAY.isoformat() and _read_journal(snapshot) == journal,
        "exact_prepared_fixture")
    require(response["prepared_snapshot_sha256"] == hashes[snapshot]
        and response["checkpoint_sha256"] == hashes[source]
        and response["payload_sha256"] == hashes[payload], "receipt_hash_mismatch")
    assert_application_contract(source)
    facts = build_daily_input_projection_preflight(source, service_date=TODAY, baseline_date=TODAY,
        allow_reconciliation_pending=True)
    require(len(facts.patients) == 1 and facts.patients[0].patient_id == "DEMO-P1"
        and facts.patients[0].display_name == PATIENT and facts.settings.therapist_names == (PT, COVER)
        and not facts.replacements and not facts.pending_reconciliation_clocks
        and sum(s.status == DailySessionStatus.THERAPIST_ABSENT for s in facts.states) == 1,
        "exact_fictional_restored_state")
    history = read_daily_replacement_fact_rows(source, include_restored=True)
    require(len(history) == 2 and sum(r.is_active and r.replacement_date == TOMORROW for r in history) == 1
        and sum(not r.is_active and r.replacement_date == TODAY for r in history) == 1, "exact_prior_history")
    _, labels = _provider_roster(facts.settings, facts.students)
    common = dict(service_date=TODAY, projection=facts.expected_projection, entries=facts.effective_base_entries,
        patients=facts.patients, provider_labels=labels, stable_entries=facts.stable_base_entries)
    before = build_master_daily_cells(source, states=facts.states, **common)
    readback = verify_final(source, expected=facts, master=before, journal=journal, history=history)
    checkpoint = VerifiedParentInitialCheckpoint(snapshot, hashes[snapshot], source, hashes[source],
        operations[0], journal, readback)
    require_current_parent_plan(response, payload, checkpoint)
    assignment, fact, patch_lines = read_one_proposal(payload, response, facts, history)
    states = tuple(build_daily_session_states(facts.sessions, absences=facts.daily_input.absences,
        cancellations=facts.daily_input.cancellations, replacements=(assignment,), target_date=TODAY))
    require(sum(s.status == DailySessionStatus.REPLACED for s in states) == 1
        and all(s.status in (DailySessionStatus.REPLACED, DailySessionStatus.ACTIVE) for s in states),
        "one_replaced_no_unresolved")
    grid = build_therapist_daily_expected_grid(source, service_date=TODAY,
        expected_provider_headers=facts.expected_therapist_grid.provider_headers,
        base_entries=facts.effective_base_entries, sessions=facts.sessions, states=states,
        patients=facts.patients, provider_labels=labels, students=facts.students)
    expected = replace(facts, replacements=(assignment,), states=states,
        expected_therapist_grid=grid, pending_reconciliation_clocks=())
    after = build_master_daily_cells(source, states=states, **common)
    # Recreate the existing solver's exact patch payload, not a second solver.
    preview = build_patient_centric_preview_plan(source, base_entries=facts.effective_base_entries,
        states=states, sessions=facts.sessions, patients=facts.patients, students=facts.students,
        rebuild_multi_member_groups=True)
    therapist = compose_outpatient_daily_plan(preview.write_plan, states=states, patients=facts.patients)
    overlay = build_master_daily_overlay_plan(source, base_entries=facts.effective_base_entries,
        states=states, patients=facts.patients)
    full = compose_master_daily_overlay(therapist, overlay)
    validate_write_plan(full)
    require(patch_lines == [_patch_line(p) for p in full.patches]
        and len(patch_lines) == response["patch_count"]
        and all(p.sheet == "THERAPIST_DAILY" for p in therapist.patches), "canonical_patch_payload_mismatch")
    # MASTER uses the established formula-aware dated writer, ensuring the
    # already refreshed other-specialty literal is not replaced by a baseline.
    require(tuple(c.address for c in before) == tuple(c.address for c in after), "master_scope_identity")
    master_cells = {a.address for b, a in zip(before, after, strict=True) if b != a}
    require_current_parent_plan(response, payload, checkpoint)
    print("PRESERVED_PROPOSAL_AND_PATCH_PAYLOAD=GREEN")
    output.mkdir(exist_ok=False)
    witness = output / "fictional-applied-native-witness.xlsm"
    if preserved is not None:
        print("STAGE=REUSE_SAVED_NATIVE_REPLACEMENT_WITNESS", flush=True)
        require(file_sha256(preserved) == hashes[preserved] and hashes[preserved] != hashes[source],
                "not_an_applied_witness")
        # No stage call, no Excel Save, no global solver. The exact already-saved
        # witness must independently match the old proposal's expected business
        # data and historical prefix before reconstructing any resources.
        copyfile(preserved, witness)
        require(file_sha256(witness) == hashes[preserved], "preserved_witness_copy_mismatch")
        verify_final(witness, expected=expected, master=after, journal=journal, history=history + (fact,))
        def read_row(book):
            raw, actual = _read_native_history(book.Worksheets(SHEET_NAME))
            require(actual == history + (fact,) and len(raw) == len(history) + 1
                and all(r[0] == i for i, r in enumerate(raw, 2)), "preserved_native_append_row_mismatch")
            return raw[-1][0]
        row = _open_native(witness, read_only=True, action=read_row)
        require(file_sha256(witness) == hashes[preserved], "preserved_witness_modified")
        print("PRESERVED_NATIVE_REPLACEMENT_READBACK=GREEN")
        print("EXCEL_SAVE_REPEATED=NO")
    else:
        copyfile(source, witness)
        original = hashes[source]
        print("STAGE=NATIVE_SINGLE_OWNER_REPLACEMENT", flush=True)
        def stage(book):
            require(file_sha256(witness) == original, "witness_baseline")
            _require_live_grid(book, facts.expected_therapist_grid)
            row = stage_fact(book, history, fact)
            stage_master_daily_cells(book, before=before, after=after,
                projection=facts.expected_projection, status_column=_find_status_column(source))
            backend = Win32ComExcelBackend()
            for patch in therapist.patches:
                cell = book.Worksheets("THERAPIST_DAILY").Range(patch.cell)
                cell.Font.Strikethrough = False
                cell.Font.Italic = False
                cell.Font.Color = backend.palette.default_black
                backend._apply_patch(book, patch)
            _require_live_grid(book, grid)
            require(read_native_journal_rows(book.Worksheets(JOURNAL_SHEET)) == journal
                and file_sha256(witness) == original and not bool(book.Saved), "nested_save_or_journal_changed")
            book.Save()
            require(bool(book.Saved), "parent_save_failed")
            return row
        row = _open_native(witness, read_only=False, action=stage)
        print("NATIVE_REPLACEMENT_SINGLE_SAVE=GREEN")
    approved = {"MASTER_SCHEDULE": master_cells,
        "THERAPIST_DAILY": {p.cell for p in therapist.patches},
        SHEET_NAME: {col + str(row) for col in "ABCDEFGHIJ"}}
    corrected = output / "fictional-applied-reconstructed.xlsm"
    reconstruct_applied_witness(source, witness, corrected, approved_cells=approved,
        preserved_geometry_resume=preserved is not None)
    print("STAGE=INDEPENDENT_REPLACEMENT_READBACK", flush=True)
    final = verify_final(corrected, expected=expected, master=after, journal=journal, history=history + (fact,))
    require(final.preflight.replacements == (assignment,) and not final.preflight.pending_reconciliation_clocks,
            "final_replacement_mismatch")
    print("NEW_REPLACEMENT_NATIVE_READBACK=GREEN")
    print("OTHER_DATE_ACTIVE_COVER_PRESERVED=GREEN")
    print("MASTER_AND_THERAPIST_NATIVE=GREEN")
    print("NEW_APPLIED_CLOCK=" + assignment.replacement_time.strftime("%H:%M"))
    print("NO_NESTED_SAVE=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replan-output", required=True, type=Path)
    parser.add_argument("--prior-output", required=True, type=Path)
    parser.add_argument("--resume-output", type=Path, help="Reuse a stopped, already saved native witness; never reapply")
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    args = parser.parse_args()
    output = ROOT / "Excel" / "previews" / ("DIOMIL_SYNTHETIC_REPLACEMENT_" + uuid4().hex[:12])
    try:
        run(args.replan_output, args.prior_output, output, resume_output=args.resume_output)
    except Exception:
        traceback.print_exc()
        print("FICTIONAL_REPLACEMENT_APPLICATION=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR=" + str(output))
        if args.resume_output is not None:
            print("REPLACEMENT_STAGE_REPEATED=NO")
            print("EXCEL_SAVE_REPEATED=NO")
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("MACROS_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    print("FICTIONAL_REPLACEMENT_APPLICATION=GREEN")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
