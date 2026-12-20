"""New actual durable PREPARED -> proposed INPUT_AND_LEDGER request/reply.

Existing fictional checkpoint only; no write, signing/enrollment, positive
phase or native Apply. Produces a report for an externally administered
verifier to inspect, not operational authority.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import sys
import traceback
from uuid import uuid4

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT/"Python"))

from tools.build_fictional_open_day_application_native import TODAY
from tools.rehearse_fictional_replacement_applied_archive_native import folder
from tools.rehearse_fictional_refreshed_replacement_gate_native import require
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_input_ledger_phase_adapter import create_input_ledger_phase_report
from rehab_excel.daily_input_journal import decode_operation_journal,append_operation_journal
from rehab_excel.daily_input_operation import DailyInputOperationPhase as Phase,advance_daily_input_operation
from rehab_excel.daily_input_phase_evidence import EvidenceKind
from rehab_excel.daily_input_phase_handoff import build_saved_phase_request,bind_saved_phase_reports
from rehab_excel.daily_input_phase_verifier_contract import validate_phase_verifier_report,PhaseVerifierNotImplementedError
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_input_verifier_attestation import VerifierAttestationError


def run(prior_folder,output):
    previews=(ROOT/"Excel"/"previews").resolve()
    prior_folder=folder(prior_folder,"DIOMIL_SYNTHETIC_REPLAN_",previews)
    require(not output.exists() and output.parent.resolve()==previews,"distinct_handoff_output")
    prepared=prior_folder/"fictional-prepared.xlsm"
    checkpoint=prior_folder/"fictional-initial-checkpoint.xlsm"
    paths=(prepared,checkpoint)
    for path in paths:
        require(path.is_file() and not path.is_symlink(),"missing_fictional_checkpoint")
        _require_fictional_marker(path)
        assert_application_contract(path)
    hashes={p:file_sha256(p) for p in paths}
    try:
        require(hashes[prepared]==hashes[checkpoint],"accepted_initial_checkpoint_no_longer_exact")
        rows=_read_journal(prepared)
        ops=decode_operation_journal(rows)
        require(len(ops)==1 and ops[0].phase==Phase.PREPARED and ops[0].service_date==TODAY.isoformat()
                and _read_journal(checkpoint)==rows,"actual_single_prepared_prefix_required")
        previous=ops[0]
        candidate=advance_daily_input_operation(previous,Phase.INPUT_AND_LEDGER_COMMITTED)
        require(bool(verify_native_excel_readonly(checkpoint,rows)),"native_actual_prepared_prefix")
        print("ACTUAL_DURABLE_PREPARED_NATIVE=GREEN")
        facts=build_daily_input_projection_preflight(prepared,service_date=TODAY,baseline_date=TODAY,
            allow_reconciliation_pending=True)
        require(len(facts.patients)==1 and facts.patients[0].patient_id=="DEMO-P1"
                and bool(facts.validated_changes),"exact_accepted_fictional_initial_facts")
        locator=checkpoint.relative_to(previews).as_posix()
        args=dict(evidence_root=previews,operation=candidate,expected_prior_rows=rows,
            checkpoint_locator=locator,expected_checkpoint_sha256=hashes[checkpoint],
            expected_artifacts=((EvidenceKind.INPUT_AND_LEDGER_REOPEN,locator,hashes[checkpoint]),))
        request=build_saved_phase_request(**args)
        output.mkdir(exist_ok=False)
        request_path=output/"fictional-unsigned-phase-request.json"
        with request_path.open("xb") as f:
            f.write(request)
        print("ACTUAL_PREPARED_FIRST_PHASE_REQUEST=GREEN")
        report_path=output/"fictional-input-ledger-report.json"
        report=create_input_ledger_phase_report(checkpoint,previous_operation=previous,operation=candidate,
            validated_changes=facts.validated_changes,patients=facts.patients,sessions=facts.sessions,
            therapist_names=facts.settings.therapist_names,evidence_root=previews,
            report_path=report_path,report_id="fictional-first-handoff-"+uuid4().hex)
        print("NATIVE_INPUT_LEDGER_REPORT=GREEN")
        result=bind_saved_phase_reports(request_bytes=request_path.read_bytes(),
            report_locators=(report_path.relative_to(previews).as_posix(),),**args)
        require(result.request_sha256==sha256(request).hexdigest()
                and result.report_sha256s==(report.report_sha256,),"native_request_response_binding")
        print("ACTUAL_SAVED_REQUEST_REPORT_BOUND=GREEN")
        skipped=advance_daily_input_operation(candidate,Phase.PROJECTIONS_VERIFIED)
        try:
            build_saved_phase_request(**{**args,"operation":skipped,
                  "expected_prior_rows":append_operation_journal(rows,candidate),
                  "expected_artifacts":((EvidenceKind.PROJECTIONS_REOPEN,locator,hashes[checkpoint]),)})
        except VerifierAttestationError:
            print("HYPOTHETICAL_PREFIX_REFUSED=GREEN")
        else:
            raise RuntimeError("hypothetical_prefix_accepted")
        try:
            validate_phase_verifier_report(report,candidate,previous_operation=previous)
        except PhaseVerifierNotImplementedError:
            print("UNSIGNED_REPORT_NOT_OPERATIONAL=GREEN")
        else:
            raise RuntimeError("phase_report_gate_unexpectedly_open")
        require(all(_read_journal(p)==rows for p in paths),"actual_prepared_journal_changed")
        print("PREPARED_JOURNAL_UNCHANGED=GREEN")
    finally:
        require(all(file_sha256(p)==h for p,h in hashes.items()),"original_evidence_changed")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--prior-output",type=Path,required=True)
    parser.add_argument("--confirm-fictional-only",action="store_true",required=True)
    args=parser.parse_args()
    output=ROOT/"Excel"/"previews"/("DIOMIL_SYNTHETIC_PHASE_HANDOFF_"+uuid4().hex[:12])
    try:
        run(args.prior_output,output)
    except Exception:
        traceback.print_exc()
        print("FICTIONAL_FIRST_SAVED_PHASE_HANDOFF=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR="+str(output))
        print("EXTERNAL_SIGNATURE_REQUEST_ONLY=YES")
        print("TEST_KEY_GENERATED=NO")
        print("EXCEL_SAVE_PERFORMED=NO")
        print("POSITIVE_JOURNAL_PHASE_APPENDED=NO")
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("MACROS_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    print("FICTIONAL_FIRST_SAVED_PHASE_HANDOFF=GREEN")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
