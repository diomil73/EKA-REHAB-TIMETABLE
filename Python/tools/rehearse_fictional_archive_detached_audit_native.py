"""Actual native archive-report -> detached file/signature audit, isolated test only.

Uses the already accepted byte-exact archive no-op. No Excel Save, journal
append, signing-key enrollment, production trust, Apply, or phase completion.
The ephemeral key signs only a proposed fictional phase for this transport test.
"""
from __future__ import annotations

import argparse
import base64
from datetime import datetime, timedelta, timezone
from hashlib import sha256
import json
from pathlib import Path
import sys
import traceback
from uuid import uuid4

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT/"Python"))

from tools.build_fictional_open_day_application_native import TODAY,TOMORROW
from tools.rehearse_fictional_replacement_applied_archive_native import folder,plan_archive
from tools.rehearse_fictional_refreshed_replacement_gate_native import require
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_applied_archive_phase_adapter import create_applied_archive_phase_report
from rehab_excel.daily_input_detached_attestation_audit import POLICY_SCHEMA,detached_claim_signing_bytes
from rehab_excel.daily_input_detached_evidence_files import audit_detached_phase_evidence_files,_read,_canonical_report
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_journal import decode_operation_journal,append_operation_journal
from rehab_excel.daily_input_journal_sheet import require_phase_authorization,DailyInputJournalSheetError
from rehab_excel.daily_input_operation import DailyInputOperationPhase as Phase,advance_daily_input_operation
from rehab_excel.daily_input_phase_verifier_contract import validate_phase_verifier_report_binding,decode_phase_verifier_report
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_input_verifier_attestation import (
    ATTESTATION_SCHEMA,decode_untrusted_attestation_claim,require_trusted_verifier_attestation,
    VerifierAttestationUnavailable,VerifierAttestationError,
)
from tools.fictional_applied_archive_package import exact_archive_changes


def canonical(value):
    return json.dumps(value,sort_keys=True,separators=(",",":"),ensure_ascii=True).encode("ascii")


def b64(value):
    return base64.b64encode(value).decode("ascii")


def utc(value):
    return value.isoformat().replace("+00:00","Z")


def write(path,data):
    with path.open("xb") as stream:
        stream.write(data)


def run(archive_folder,applied_folder,replan_folder,output,*,preserved=False):
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    from cryptography.hazmat.primitives.serialization import Encoding,PublicFormat

    previews=(ROOT/"Excel"/"previews").resolve()
    archive_folder=folder(archive_folder,"DIOMIL_SYNTHETIC_ARCHIVE_",previews)
    applied_folder=folder(applied_folder,"DIOMIL_SYNTHETIC_REPLACEMENT_",previews)
    replan_folder=folder(replan_folder,"DIOMIL_SYNTHETIC_REPLAN_",previews)
    archive=archive_folder/"fictional-applied-archive-reconstructed.xlsm"
    applied=applied_folder/"fictional-applied-reconstructed.xlsm"
    replan=replan_folder/"fictional-restored-reconstructed.xlsm"
    sources=(archive,applied,replan)
    if preserved:
        output=folder(output,"DIOMIL_SYNTHETIC_ATTESTATION_",previews)
        report_path=output/"fictional-proposed-archive-report.json"
        claim_path=output/"fictional-test-only-claim.json"
        policy_path=output/"fictional-test-only-public-policy.json"
        envelopes=(report_path,claim_path,policy_path)
        require(all(p.is_file() and not p.is_symlink() for p in envelopes),"preserved_proof_files_required")
    else:
        require(not output.exists() and output.parent.resolve()==previews,"distinct_audit_output_required")
        envelopes=()

    for path in sources:
        require(path.is_file() and not path.is_symlink(),"missing_fictional_evidence")
        _require_fictional_marker(path)
        assert_application_contract(path)
    hashes={p:file_sha256(p) for p in (*sources,*envelopes)}
    try:
        require(hashes[archive]==hashes[applied],"accepted_archive_noop_bytes_differ")
        rows=_read_journal(archive)
        ops=decode_operation_journal(rows)
        require(len(ops)==1 and ops[0].phase==Phase.PREPARED and ops[0].service_date==TODAY.isoformat()
                and all(_read_journal(p)==rows for p in sources),"exact_fixture_prepared_journal")
        print("ACCEPTED_NATIVE_ARCHIVE_SOURCE_BOUND=GREEN",flush=True)
        facts=build_daily_input_projection_preflight(archive,service_date=TODAY,baseline_date=TODAY)
        require(len(facts.patients)==1 and facts.patients[0].patient_id=="DEMO-P1"
                and not facts.pending_reconciliation_clocks and len(facts.replacements)==1,
                "strict_fixture_identity")
        update,*_=plan_archive(archive,replan,facts)
        require(not exact_archive_changes(update,TODAY)
                and {g.service_date for g in update.after}=={TODAY,TOMORROW},"expected_archive_noop")
        # A proposed journal history in memory only, NOT durable phases and NOT
        # a claim that the earlier phase evidence has authenticated execution.
        previous=ops[0]
        proposal_rows=rows
        for phase in (Phase.INPUT_AND_LEDGER_COMMITTED,Phase.PROJECTIONS_VERIFIED,Phase.REPLACEMENTS_RESOLVED):
            previous=advance_daily_input_operation(previous,phase)
            proposal_rows=append_operation_journal(proposal_rows,previous)
        candidate=advance_daily_input_operation(previous,Phase.APPLIED_ARCHIVE_VERIFIED)
        if preserved:
            # Replay only the original fictional signature at its original
            # issuance time for the transport regression. This is NOT a fresh
            # report, live attestation, key enrollment or production clock.
            def load_proof(p):
                return _read(previews,p.relative_to(previews).as_posix(),128*1024)[2]
            report=decode_phase_verifier_report(_canonical_report(load_proof(report_path)))
            claim=decode_untrusted_attestation_claim(load_proof(claim_path))
            policy=load_proof(policy_path)
            pin=sha256(policy).hexdigest()
            require(report.report_id.startswith("fictional-detached-")
                    and claim.signer_key_id.startswith("fictional-test-only-")
                    and report.evidence_artifact==archive.relative_to(previews).as_posix()
                    and report.evidence_sha256==hashes[archive],"preserved_native_report_identity")
            validate_phase_verifier_report_binding(report,candidate,previous_operation=previous)
            now=datetime.fromisoformat(claim.issued_at_utc.replace("Z","+00:00"))
            require(now<=datetime.now(timezone.utc),"preserved_test_issue_time_in_future")
            print("PRESERVED_NATIVE_REPORT_REBOUND=GREEN",flush=True)
            print("HISTORICAL_TEST_CLOCK_ONLY=YES",flush=True)
            print("NATIVE_REPORT_REPEATED=NO",flush=True)
            print("NEW_TEST_KEY_GENERATED=NO",flush=True)
        else:
            output.mkdir(exist_ok=False)
            report_path=output/"fictional-proposed-archive-report.json"
            report=create_applied_archive_phase_report(archive,previous_operation=previous,operation=candidate,
                expected_update=update,evidence_root=previews,report_path=report_path,
                report_id="fictional-detached-"+uuid4().hex)
            validate_phase_verifier_report_binding(report,candidate,previous_operation=previous)
            print("NATIVE_PROPOSED_ARCHIVE_REPORT=GREEN",flush=True)
            # Test-only cryptographic roundtrip: private key exists only in memory,
            # never enrolled or persisted, and no existing authorizer trusts it.
            key=Ed25519PrivateKey.generate()
            now=datetime.now(timezone.utc).replace(microsecond=0)
            verified=datetime.fromisoformat(report.verified_at_utc.replace("Z","+00:00"))
            require(verified<=now,"native_report_time_in_future")
            key_id="fictional-test-only-"+uuid4().hex
            build=file_sha256(Path(__file__))
            policy=canonical(dict(schema=POLICY_SCHEMA,valid_from_utc=utc(verified-timedelta(seconds=1)),
                valid_until_utc=utc(now+timedelta(minutes=10)),max_claim_seconds=900,revoked_key_ids=[],
                grants=[dict(key_id=key_id,public_key_b64=b64(key.public_key().public_bytes(Encoding.Raw,PublicFormat.Raw)),
                    verifier_id=report.verifier_id,contract_version=report.contract_version,
                    evidence_kind=report.evidence_kind,build_sha256=build)]))
            pin=sha256(policy).hexdigest()
            fields={k:getattr(report,k) for k in ("verifier_id","contract_version","evidence_kind","report_sha256",
                "source_workbook_sha256","operation_id","service_date","journal_revision","journal_phase")}
            fields.update(schema=ATTESTATION_SCHEMA,verifier_build_sha256=build,signer_key_id=key_id,
                signature_algorithm="Ed25519",signature_b64=b64(bytes(64)),issued_at_utc=utc(now),
                expires_at_utc=utc(now+timedelta(minutes=5)))
            placeholder=decode_untrusted_attestation_claim(canonical(fields))
            fields["signature_b64"]=b64(key.sign(detached_claim_signing_bytes(placeholder,
                operation=candidate,prior_rows=proposal_rows,policy_sha256=pin)))
            claim_raw=canonical(fields)
            claim=decode_untrusted_attestation_claim(claim_raw)
            claim_path=output/"fictional-test-only-claim.json"
            write(claim_path,claim_raw)
            write(output/"fictional-test-only-public-policy.json",policy)
            del key
        args=dict(evidence_root=previews,proof_locators=((report_path.relative_to(previews).as_posix(),
                    claim_path.relative_to(previews).as_posix()),),operation=candidate,prior_rows=proposal_rows,
                    policy_bytes=policy,independently_pinned_policy_sha256=pin,trusted_now_utc=now)
        audit=audit_detached_phase_evidence_files(**args)
        require(audit.report_sha256s==(report.report_sha256,) and audit.evidence_sha256s==(hashes[archive],),
                "detached_native_archive_binding_differed")
        print("NATIVE_REPORT_FILE_SIGNATURE_AUDIT=GREEN",flush=True)
        if preserved:
            # The exact same proof must still fail at expiry; no renewal of
            # the signed window or trusted-current-time claim is made.
            expires=datetime.fromisoformat(claim.expires_at_utc.replace("Z","+00:00"))
            try:
                audit_detached_phase_evidence_files(**{**args,"trusted_now_utc":expires})
            except VerifierAttestationError:
                print("EXPIRED_TEST_PROOF_DENIED=GREEN")
            else:
                raise RuntimeError("expired_test_proof_incorrectly_accepted")
        try:
            audit_detached_phase_evidence_files(**{**args,"prior_rows":rows})
        except VerifierAttestationError:
            print("ACTUAL_PREPARED_PREFIX_CANNOT_SKIP_PHASES=GREEN")
        else:
            raise RuntimeError("actual_journal_prefix_incorrectly_accepted")
        try:
            require_trusted_verifier_attestation(report,claim)
        except VerifierAttestationUnavailable:
            print("UNENROLLED_TEST_KEY_DENIED=GREEN")
        else:
            raise RuntimeError("test_key_incorrectly_trusted")
        try:
            require_phase_authorization(candidate,expected_prior_rows=proposal_rows,reports=(report,),claims=(claim,))
        except DailyInputJournalSheetError:
            print("PRODUCTION_PHASE_AUTHORIZATION_DENIED=GREEN")
        else:
            raise RuntimeError("production_gate_incorrectly_open")
        require(all(_read_journal(p)==rows for p in sources),"original_journal_changed")
        print("PREPARED_JOURNAL_UNCHANGED=GREEN")
    finally:
        require(all(file_sha256(p)==h for p,h in hashes.items()),"original_evidence_changed")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--archive-output",type=Path,required=True)
    parser.add_argument("--applied-output",type=Path,required=True)
    parser.add_argument("--replan-output",type=Path,required=True)
    parser.add_argument("--preserved-test-output",type=Path,help="historical fictional transport replay only; no new native read or key")
    parser.add_argument("--confirm-fictional-only",action="store_true",required=True)
    args=parser.parse_args()
    output=args.preserved_test_output or ROOT/"Excel"/"previews"/("DIOMIL_SYNTHETIC_ATTESTATION_"+uuid4().hex[:12])
    try:
        run(args.archive_output,args.applied_output,args.replan_output,output,preserved=args.preserved_test_output is not None)
    except Exception:
        traceback.print_exc()
        print("FICTIONAL_NATIVE_DETACHED_ARCHIVE_AUDIT=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR="+str(output))
        print("TEST_KEY_ENROLLED=NO")
        print("EXCEL_SAVE_PERFORMED=NO")
        print("POSITIVE_JOURNAL_PHASE_APPENDED=NO")
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("MACROS_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    print("FICTIONAL_NATIVE_DETACHED_ARCHIVE_AUDIT=GREEN")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
