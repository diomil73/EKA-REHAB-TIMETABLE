"""Continue the accepted fictional replacement into the existing Applied Archive.

No solver, replacement stage, production Apply, journal authorization/append,
or finalization. One parent native Save on an isolated archive witness, then
reconstruct only the witnessed archive literals on exact original resources.
An already-current archive uses an exact copy and native no-op readback,
without any Excel Save or journal phase.
"""
from __future__ import annotations
import argparse
from dataclasses import replace
import json
from pathlib import Path
from shutil import copyfile
import sys
import traceback
from types import SimpleNamespace
from uuid import uuid4

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT/"Python"))

from openpyxl import load_workbook
from tools.build_fictional_open_day_application_native import TODAY,TOMORROW,PT,PATIENT
from tools.rehearse_fictional_refreshed_replacement_gate_native import COVER,require
from tools.rehearse_fictional_replanned_replacement_native import verify_final,read_one_proposal
from tools.prepare_global_replacements_in_place import require_current_parent_plan
from tools.fictional_applied_archive_package import exact_archive_changes,reconstruct_archive
from rehab_core.daily_state import build_daily_session_states,DailySessionStatus
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.daily_input_applied_archive import APPLIED_SHEET,read_applied_archive,applied_archive_rows,plan_applied_archive_update
from rehab_excel.daily_input_applied_archive_native import verify_applied_archive_native_readonly,_rows_from_native
from rehab_excel.daily_input_applied_state import verify_day_input
from rehab_excel.daily_input_draft_archive import ARCHIVE_SHEET,archive_rows,read_archive_sheet,capture_daily_input,_area
from rehab_excel.daily_input_input_ledger_native import _snapshot_native_ledger
from rehab_excel.daily_input_reader import _parse_date
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_journal import JOURNAL_SHEET,decode_operation_journal
from rehab_excel.daily_input_journal_sheet import read_native_journal_rows
from rehab_excel.daily_input_operation import DailyInputOperationPhase
from rehab_excel.daily_input_parent_initial_checkpoint import VerifiedParentInitialCheckpoint
from rehab_excel.daily_input_parent_applied_archive import (
    stage_applied_archive_rows,_require_live_raw_form,_require_same_nonarchive_facts,
)
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight,_provider_roster
from rehab_excel.daily_input_therapist_projection_expected import build_therapist_daily_expected_grid
from rehab_excel.daily_input_switch_candidate import _open_native
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_replacement_facts import read_daily_replacement_fact_rows
from rehab_excel.finalized_day_snapshots import read_finalized_day_snapshots
from rehab_excel.master_daily_projection import build_master_daily_cells


def folder(path,prefix,previews):
    require(path.is_dir() and not path.is_symlink() and path.resolve().parent==previews
        and path.name.startswith(prefix),"isolated_fictional_evidence_required")
    return path.resolve()


def plan_archive(source, replan, facts):
    """Use the accepted raw applied candidate and prior independent archive."""
    original=load_workbook(replan,data_only=False,read_only=False,keep_vba=False)
    current=load_workbook(source,data_only=False,read_only=False,keep_vba=False)
    try:
        old_form=capture_daily_input(original["DAILY_INPUT"],parse_date=_parse_date)
        candidate=capture_daily_input(current["DAILY_INPUT"],parse_date=_parse_date)
        require(archive_rows((candidate,))==archive_rows((old_form,)) and candidate.service_date==TODAY,
                "validated_form_changed_after_replacement")
        old=read_applied_archive(original[APPLIED_SHEET])
        existing=read_applied_archive(current[APPLIED_SHEET])
        require(applied_archive_rows(old)==applied_archive_rows(existing)
            and {g.service_date for g in existing}=={TODAY,TOMORROW},"previous_archive_changed")
        previous=next(g for g in old if g.service_date==TODAY)
        drafts=read_archive_sheet(original[ARCHIVE_SHEET])
        require(archive_rows(read_archive_sheet(current[ARCHIVE_SHEET]))==archive_rows(drafts)
            and {g.service_date for g in drafts}=={TODAY,TOMORROW},"draft_archive_changed")
        finalized=read_finalized_day_snapshots(replan)
        require(read_finalized_day_snapshots(source)==finalized,"finalized_history_changed")
        finals=tuple(r.service_date for r in finalized if r.status.value=="CURRENT_FINAL")
        update=plan_applied_archive_update(existing=existing,expected_previous=previous,
            candidate=candidate,ledger_sheet=current["DAILY_CHANGE_LEDGER"],finalized_dates=finals,
            patients=facts.patients,sessions=facts.sessions,therapist_names=facts.settings.therapist_names)
        require(applied_archive_rows(tuple(g for g in update.before if g.service_date!=TODAY))==
            applied_archive_rows(tuple(g for g in update.after if g.service_date!=TODAY)),"other_day_archive_changed")
        areas=(_area(current["DAILY_INPUT"],"PY_THERAPISTS"),_area(current["DAILY_INPUT"],"PY_PATIENTS"))
    finally:
        current.close()
        original.close()
    return update,candidate,drafts,finalized,areas


def verify_archive(path,*,update,expected,master,journal,history,drafts,finalized):
    digest=file_sha256(path)
    archive=verify_applied_archive_native_readonly(path,expected_update=update)
    result=verify_final(path,expected=expected,master=master,journal=journal,history=history)
    native_drafts=_open_native(path,read_only=True,action=lambda book:
        _rows_from_native(book.Worksheets(ARCHIVE_SHEET),max_rows=10000,sheet_name=ARCHIVE_SHEET))
    require(native_drafts==archive_rows(drafts) and read_finalized_day_snapshots(path)==finalized
        and archive.workbook_sha256==result.source_workbook_sha256==digest and file_sha256(path)==digest,
        "archive_draft_or_history_readback_mismatch")


def run(applied_folder,replan_folder,prior_folder,output,*,resume_output=None):
    previews=(ROOT/"Excel"/"previews").resolve()
    applied_folder=folder(applied_folder,"DIOMIL_SYNTHETIC_REPLACEMENT_",previews)
    replan_folder=folder(replan_folder,"DIOMIL_SYNTHETIC_REPLAN_",previews)
    prior_folder=folder(prior_folder,"DIOMIL_SYNTHETIC_REPLAN_",previews)
    require(replan_folder!=prior_folder and output.parent.resolve()==previews and not output.exists(),
            "distinct_archive_output_required")
    source=applied_folder/"fictional-applied-reconstructed.xlsm"
    replan=replan_folder/"fictional-restored-reconstructed.xlsm"
    payload=replan_folder/"replacement-plan.tsv"
    response_path=replan_folder/"replacement-response.json"
    snapshot=prior_folder/"fictional-prepared.xlsm"
    paths=(source,replan,payload,response_path,snapshot)
    preserved=None
    if resume_output is not None:
        resume_folder=folder(resume_output,"DIOMIL_SYNTHETIC_ARCHIVE_",previews)
        require(not (resume_folder/"fictional-applied-archive-reconstructed.xlsm").exists(),
                "unexpected_existing_archive_reconstruction")
        preserved=resume_folder/"fictional-applied-archive-native-witness.xlsm"
        paths+=(preserved,)
    for path in paths:
        require(path.is_file() and not path.is_symlink(),"missing_preserved_evidence")
    for path in (source,replan,snapshot)+((preserved,) if preserved is not None else ()):
        _require_fictional_marker(path)
    hashes={p:file_sha256(p) for p in paths}
    try:
        continue_archive(source,replan,payload,response_path,snapshot,output,hashes,preserved=preserved)
    finally:
        require(all(file_sha256(p)==h for p,h in hashes.items()),"original_evidence_changed")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")


def continue_archive(source,replan,payload,response_path,snapshot,output,hashes,*,preserved=None):
    print("STAGE=BIND_ACCEPTED_REPLACEMENT_AND_APPLIED_INPUT",flush=True)
    response=json.loads(response_path.read_text(encoding="utf-8-sig"))
    journal=_read_journal(replan)
    ops=decode_operation_journal(journal)
    require(len(ops)==1 and ops[0].phase==DailyInputOperationPhase.PREPARED
        and ops[0].service_date==TODAY.isoformat() and _read_journal(snapshot)==journal
        and _read_journal(source)==journal,"exact_fixture_prepared_journal")
    require(response["prepared_snapshot_sha256"]==hashes[snapshot] and response["checkpoint_sha256"]==hashes[replan]
        and response["payload_sha256"]==hashes[payload],"original_proposal_receipt")
    base=build_daily_input_projection_preflight(replan,service_date=TODAY,baseline_date=TODAY,
        allow_reconciliation_pending=True)
    require(len(base.patients)==1 and base.patients[0].patient_id=="DEMO-P1"
        and base.patients[0].display_name==PATIENT and base.settings.therapist_names==(PT,COVER)
        and not base.replacements and not base.pending_reconciliation_clocks,"strict_fixture_identity")
    prior_history=read_daily_replacement_fact_rows(replan,include_restored=True)
    require(len(prior_history)==2 and sum(r.is_active and r.replacement_date==TOMORROW for r in prior_history)==1
        and sum(not r.is_active and r.replacement_date==TODAY for r in prior_history)==1,"exact_prior_history")
    _,labels=_provider_roster(base.settings,base.students)
    common=dict(service_date=TODAY,projection=base.expected_projection,entries=base.effective_base_entries,
        patients=base.patients,provider_labels=labels,stable_entries=base.stable_base_entries)
    before=build_master_daily_cells(replan,states=base.states,**common)
    readback=verify_final(replan,expected=base,master=before,journal=journal,history=prior_history)
    checkpoint=VerifiedParentInitialCheckpoint(snapshot,hashes[snapshot],replan,hashes[replan],ops[0],journal,readback)
    require_current_parent_plan(response,payload,checkpoint)
    assignment,fact,_=read_one_proposal(payload,response,base,prior_history)
    states=tuple(build_daily_session_states(base.sessions,absences=base.daily_input.absences,
        cancellations=base.daily_input.cancellations,replacements=(assignment,),target_date=TODAY))
    require(sum(s.status==DailySessionStatus.REPLACED for s in states)==1 and
        all(s.status in (DailySessionStatus.REPLACED,DailySessionStatus.ACTIVE) for s in states),"resolved_fixture_state")
    grid=build_therapist_daily_expected_grid(replan,service_date=TODAY,
        expected_provider_headers=base.expected_therapist_grid.provider_headers,
        base_entries=base.effective_base_entries,sessions=base.sessions,states=states,
        patients=base.patients,provider_labels=labels,students=base.students)
    expected=replace(base,replacements=(assignment,),states=states,expected_therapist_grid=grid,
        pending_reconciliation_clocks=())
    master=build_master_daily_cells(replan,states=states,**common)
    history=prior_history+(fact,)
    verify_final(source,expected=expected,master=master,journal=journal,history=history)
    assert_application_contract(source)
    update,candidate,drafts,finalized,areas=plan_archive(source,replan,expected)
    changes=exact_archive_changes(update,TODAY)
    print("ACCEPTED_REPLACEMENT_AND_RAW_FORM=GREEN")
    require(bool(changes) or preserved is None,"unexpected_saved_witness_for_archive_noop")
    output.mkdir(exist_ok=False)
    corrected=output/"fictional-applied-archive-reconstructed.xlsm"

    def verify_live_input(book):
        _require_live_raw_form(book,SimpleNamespace(candidate=candidate,therapist_area=areas[0],patient_area=areas[1]))
        ledger=_snapshot_native_ledger(book.Worksheets("DAILY_CHANGE_LEDGER"),limit=10000)
        try:
            verify_day_input(draft=candidate,applied_grid=candidate,ledger_sheet=ledger.active,
                patients=expected.patients,sessions=expected.sessions,therapist_names=expected.settings.therapist_names)
        finally:
            ledger.close()

    if not changes:
        print("STAGE=NATIVE_APPLIED_ARCHIVE_NOOP",flush=True)
        copyfile(source,corrected)
        def noop(book):
            require(file_sha256(corrected)==hashes[source],"archive_noop_baseline")
            verify_live_input(book)
            saved=bool(book.Saved)
            before=_rows_from_native(book.Worksheets(APPLIED_SHEET),max_rows=10000,sheet_name=APPLIED_SHEET)
            require(before==update.expected_rows,"archive_noop_prior_rows")
            changed=stage_applied_archive_rows(book,update=update)
            require(changed==() and bool(book.Saved)==saved
                and _rows_from_native(book.Worksheets(APPLIED_SHEET),max_rows=10000,sheet_name=APPLIED_SHEET)==before
                and read_native_journal_rows(book.Worksheets(JOURNAL_SHEET))==journal
                and file_sha256(corrected)==hashes[source],"archive_noop_mutation_or_nested_save")
            verify_live_input(book)
        _open_native(corrected,read_only=False,action=noop)
        require(file_sha256(corrected)==hashes[source],"archive_noop_disk_mutation")
        print("APPLIED_ARCHIVE_ALREADY_MATCHED=YES")
        print("NATIVE_APPLIED_ARCHIVE_NOOP=GREEN")
        print("EXCEL_SAVE_PERFORMED=NO")
        print("ALL_PACKAGE_MEMBERS_BYTE_EXACT=GREEN")
    else:
        write_archive_witness(source,output,hashes,preserved=preserved,update=update,changes=changes,
            expected=expected,master=master,journal=journal,history=history,drafts=drafts,
            finalized=finalized,verify_live_input=verify_live_input)

    _require_fictional_marker(corrected)
    assert_application_contract(corrected)
    _require_same_nonarchive_facts(source,corrected)
    print("STAGE=INDEPENDENT_APPLIED_ARCHIVE_READBACK",flush=True)
    verify_archive(corrected,update=update,expected=expected,master=master,journal=journal,
        history=history,drafts=drafts,finalized=finalized)
    if not changes:
        require(file_sha256(corrected)==hashes[source],"archive_noop_final_disk_mutation")
    print("APPLIED_ARCHIVE_NATIVE_READBACK=GREEN")
    print("TODAY_APPLIED_INPUT_UPDATED=GREEN" if changes else "TODAY_APPLIED_INPUT_ALREADY_CURRENT=GREEN")
    print("TOMORROW_APPLIED_AND_DRAFTS_PRESERVED=GREEN")
    print("REPLACEMENT_AND_MASTER_THERAPIST_PRESERVED=GREEN")
    print("FINALIZED_HISTORY_AND_PREPARED_JOURNAL_PRESERVED=GREEN")
    print("NO_NESTED_SAVE=YES")


def write_archive_witness(source,output,hashes,*,preserved,update,changes,expected,master,journal,
                          history,drafts,finalized,verify_live_input):
    require(bool(changes),"changed_archive_witness_requires_delta")
    witness=output/"fictional-applied-archive-native-witness.xlsm"
    if preserved is not None:
        print("STAGE=REUSE_SAVED_NATIVE_ARCHIVE_WITNESS",flush=True)
        require(file_sha256(preserved)==hashes[preserved] and hashes[preserved]!=hashes[source],
                "not_saved_archive_witness")
        copyfile(preserved,witness)
        require(file_sha256(witness)==hashes[preserved],"archive_witness_copy_mismatch")
        print("ARCHIVE_STAGE_REPEATED=NO")
        print("EXCEL_SAVE_REPEATED=NO")
    else:
        print("STAGE=NATIVE_APPLIED_ARCHIVE_SINGLE_OWNER",flush=True)
        copyfile(source,witness)
        def stage(book):
            require(file_sha256(witness)==hashes[source],"archive_witness_baseline")
            verify_live_input(book)
            changed=stage_applied_archive_rows(book,update=update)
            expected_addresses={chr(64+col)+str(row) for row,col in changed}
            require(expected_addresses==set(changes) and file_sha256(witness)==hashes[source]
                and not bool(book.Saved) and read_native_journal_rows(book.Worksheets(JOURNAL_SHEET))==journal,
                "archive_scope_or_nested_save")
            book.Save()
            require(bool(book.Saved),"archive_single_save_failed")
        _open_native(witness,read_only=False,action=stage)
        print("NATIVE_APPLIED_ARCHIVE_SINGLE_SAVE=GREEN")
    verify_archive(witness,update=update,expected=expected,master=master,journal=journal,
        history=history,drafts=drafts,finalized=finalized)
    print("NATIVE_ARCHIVE_WITNESS_READBACK=GREEN")
    corrected=output/"fictional-applied-archive-reconstructed.xlsm"
    reconstruct_archive(source,witness,corrected,changes=changes)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--applied-output",required=True,type=Path)
    parser.add_argument("--replan-output",required=True,type=Path)
    parser.add_argument("--prior-output",required=True,type=Path)
    parser.add_argument("--resume-output",type=Path,help="Reuse previously saved archive witness without staging again")
    parser.add_argument("--confirm-fictional-only",required=True,action="store_true")
    args=parser.parse_args()
    output=ROOT/"Excel"/"previews"/("DIOMIL_SYNTHETIC_ARCHIVE_"+uuid4().hex[:12])
    try:
        run(args.applied_output,args.replan_output,args.prior_output,output,resume_output=args.resume_output)
    except Exception:
        traceback.print_exc()
        print("FICTIONAL_APPLIED_ARCHIVE=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR="+str(output))
        print("REPLACEMENT_STAGE_REPEATED=NO")
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("MACROS_EXECUTED=NO")
        print("POSITIVE_JOURNAL_PHASE_APPENDED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    print("FICTIONAL_APPLIED_ARCHIVE=GREEN")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
