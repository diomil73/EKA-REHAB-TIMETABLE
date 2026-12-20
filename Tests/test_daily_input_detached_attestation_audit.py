"""Ephemeral test-only keys. Never enrolled; production gate must remain closed."""
from datetime import datetime, timezone
from hashlib import sha256
import base64
import json
import unittest

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from cryptography.hazmat.primitives.serialization import Encoding, PublicFormat

from rehab_excel.daily_input_detached_attestation_audit import (
    POLICY_SCHEMA, audit_detached_phase_evidence, detached_claim_signing_bytes,
)
from rehab_excel.daily_input_journal import append_operation_journal
from rehab_excel.daily_input_operation import (
    DailyInputOperation, DailyInputOperationPhase as Phase, advance_daily_input_operation,
)
from rehab_excel.daily_input_phase_evidence import EvidenceKind, required_evidence_for_transition
from rehab_excel.daily_input_phase_verifier_contract import (
    VERIFIER_CONTRACTS, create_phase_verifier_report, validate_phase_verifier_report,
    PhaseVerifierNotImplementedError,
)
from rehab_excel.daily_input_verifier_attestation import (
    ATTESTATION_SCHEMA, VerifierAttestationError, VerifierAttestationUnavailable,
    decode_untrusted_attestation_claim, require_trusted_verifier_attestation,
)

NOW = datetime(2026, 11, 25, 10, 5, tzinfo=timezone.utc)
BUILD = "b" * 64
KEY = "test-only-key"


def canonical(value):
    return json.dumps(value, sort_keys=True, separators=(",", ":"), ensure_ascii=True).encode("ascii")


def digest(raw):
    return sha256(raw).hexdigest()


def b64(raw):
    return base64.b64encode(raw).decode("ascii")


class DetachedAuditTests(unittest.TestCase):
    def setUp(self):
        self.private = Ed25519PrivateKey.generate()
        pub = b64(self.private.public_key().public_bytes(Encoding.Raw, PublicFormat.Raw))
        self.policy = dict(schema=POLICY_SCHEMA, valid_from_utc="2026-11-25T10:00:00Z",
            valid_until_utc="2026-11-25T11:00:00Z", max_claim_seconds=900, revoked_key_ids=[],
            grants=[dict(key_id=KEY, public_key_b64=pub, verifier_id=c.verifier_id,
                        contract_version=c.contract_version, evidence_kind=k.value, build_sha256=BUILD)
                    for k,c in VERIFIER_CONTRACTS.items()])
        self.prepared = DailyInputOperation("test-op", "a" * 64, "2026-11-25")

    def proof(self, op, rows, kind, *, claim_changes=None, report_changes=None, signer=None):
        contract = VERIFIER_CONTRACTS[kind]
        artifact = f"synthetic-only:{kind.value}".encode()
        h = digest(artifact)
        fields = dict(report_id=f"test-{op.revision}-{kind.value}", operation_id=op.operation_id,
            source_workbook_sha256=op.source_sha256, service_date=op.service_date,
            journal_revision=op.revision, journal_phase=op.phase.value, evidence_kind=kind.value,
            verifier_id=contract.verifier_id, contract_version=contract.contract_version,
            verification_method=contract.verification_method, verification_result="VERIFIED",
            evidence_artifact="synthetic/test.bin", evidence_sha256=h, inspected_scope=list(contract.required_scope),
            native_excel_version="TEST" if contract.requires_native_excel else None,
            package_audit_sha256="d"*64 if contract.requires_package_audit else None,
            prepared_snapshot_sha256=h if kind==EvidenceKind.PREPARED_SNAPSHOT else
                ("e"*64 if contract.requires_prepared_snapshot_binding else None),
            verified_at_utc="2026-11-25T10:03:00Z")
        fields.update(report_changes or {})
        report = create_phase_verifier_report(**fields)
        fields = {k:getattr(report,k) for k in ("verifier_id","contract_version","evidence_kind","report_sha256",
            "source_workbook_sha256","operation_id","service_date","journal_revision","journal_phase")}
        fields.update(schema=ATTESTATION_SCHEMA, verifier_build_sha256=BUILD, signer_key_id=KEY,
            signature_algorithm="Ed25519", signature_b64=b64(bytes(64)),
            issued_at_utc="2026-11-25T10:04:00Z", expires_at_utc="2026-11-25T10:12:00Z")
        fields.update(claim_changes or {})
        claim = decode_untrusted_attestation_claim(canonical(fields))
        fields["signature_b64"] = b64((signer or self.private).sign(detached_claim_signing_bytes(
            claim, operation=op, prior_rows=rows, policy_sha256=digest(canonical(self.policy)))))
        return report.to_json().encode("ascii"), canonical(fields), artifact

    def audit(self, op, rows, proofs, **overrides):
        policy = canonical(self.policy)
        args = dict(operation=op, prior_rows=rows, proofs=proofs, policy_bytes=policy,
                    independently_pinned_policy_sha256=digest(policy), trusted_now_utc=NOW)
        args.update(overrides)
        return audit_detached_phase_evidence(**args)

    def test_complete_pending_and_failed_rollback_audit_matrix(self):
        for mode in ("normal", "pending", "failure"):
            rows = ()
            op = self.prepared
            sequence = [Phase.INPUT_AND_LEDGER_COMMITTED, Phase.PROJECTIONS_VERIFIED]
            if mode=="pending":
                sequence += [Phase.PENDING_OPERATOR_DECISION]
            if mode=="failure":
                sequence += [Phase.FAILED,Phase.ROLLED_BACK]
            else:
                sequence += [Phase.REPLACEMENTS_RESOLVED,Phase.APPLIED_ARCHIVE_VERIFIED,Phase.COMPLETE]
            for phase in [Phase.PREPARED]+sequence:
                prior = op
                if phase!=Phase.PREPARED:
                    kwargs = ({"failure_code":"TEST","failure_detail":"synthetic"} if phase==Phase.FAILED else
                              {"rollback_verified":True} if phase==Phase.ROLLED_BACK else
                              {"operator_resolution":"manual_completed"} if prior.phase==Phase.PENDING_OPERATOR_DECISION else {})
                    op=advance_daily_input_operation(prior,phase,**kwargs)
                kinds=(EvidenceKind.PREPARED_SNAPSHOT,) if phase==Phase.PREPARED else required_evidence_for_transition(prior,op)
                proofs=tuple(self.proof(op,rows,k) for k in kinds)
                result=self.audit(op,rows,proofs)
                self.assertEqual((result.phase,result.revision,len(result.report_sha256s)),
                                 (phase.value,op.revision,len(kinds)))
                if len(kinds)==2:
                    with self.assertRaises(VerifierAttestationError): self.audit(op,rows,proofs[:1])
                    alternate=advance_daily_input_operation(prior,phase,operator_resolution="automatic_accepted")
                    with self.assertRaises(VerifierAttestationError): self.audit(alternate,rows,proofs)
                rows=append_operation_journal(rows,op)
                with self.assertRaises(VerifierAttestationError): self.audit(op,rows,proofs)

    def test_invalid_key_build_signature_time_and_artifact(self):
        op=self.prepared
        k=EvidenceKind.PREPARED_SNAPSHOT
        good=self.proof(op,(),k)
        cases=[
            self.proof(op,(),k,signer=Ed25519PrivateKey.generate()),
            self.proof(op,(),k,claim_changes={"verifier_build_sha256":"c"*64}),
            self.proof(op,(),k,claim_changes={"signer_key_id":"unknown"}),
            self.proof(op,(),k,claim_changes={"issued_at_utc":"2026-11-25T10:06:00Z"}),
            self.proof(op,(),k,claim_changes={"expires_at_utc":"2026-11-25T10:05:00Z"}),
            self.proof(op,(),k,claim_changes={"expires_at_utc":"2026-11-25T10:30:00Z"}),
            self.proof(op,(),k,report_changes={"verification_result":"REJECTED"}),
            self.proof(op,(),k,report_changes={"inspected_scope":["fake"]}),
            (good[0],good[1],b"altered"),
        ]
        for proof in cases:
            with self.subTest(proof=proof[1][:32]):
                with self.assertRaises(VerifierAttestationError): self.audit(op,(),(proof,))
        with self.assertRaises(VerifierAttestationError):
            self.audit(op,(),(good,),independently_pinned_policy_sha256="f"*64)
        self.policy["revoked_key_ids"]=[KEY]
        revoked=self.proof(op,(),k)
        with self.assertRaises(VerifierAttestationError): self.audit(op,(),(revoked,))

    def test_failure_detail_is_bound_to_signature_and_gate_stays_closed(self):
        rows=append_operation_journal((),self.prepared)
        op=advance_daily_input_operation(self.prepared,Phase.FAILED,failure_code="TEST",failure_detail="one")
        proof=self.proof(op,rows,EvidenceKind.FAILURE_DIAGNOSTIC)
        alternate=advance_daily_input_operation(self.prepared,Phase.FAILED,failure_code="TEST",failure_detail="two")
        self.audit(op,rows,(proof,))
        with self.assertRaises(VerifierAttestationError): self.audit(alternate,rows,(proof,))
        from rehab_excel.daily_input_phase_verifier_contract import decode_phase_verifier_report
        report=decode_phase_verifier_report(proof[0])
        claim=decode_untrusted_attestation_claim(proof[1])
        with self.assertRaises(VerifierAttestationUnavailable):
            require_trusted_verifier_attestation(report,claim)
        with self.assertRaises(PhaseVerifierNotImplementedError):
            validate_phase_verifier_report(report,op,previous_operation=self.prepared)

    def test_policy_rotation_and_altered_prior_history_cannot_replay(self):
        op=self.prepared
        proof=self.proof(op,(),EvidenceKind.PREPARED_SNAPSHOT)
        self.audit(op,(),(proof,))
        self.policy["max_claim_seconds"]=800
        with self.assertRaises(VerifierAttestationError): self.audit(op,(),(proof,))
        rows=append_operation_journal((),op)
        fail=advance_daily_input_operation(op,Phase.FAILED,failure_code="TEST",failure_detail="a")
        rolled=advance_daily_input_operation(fail,Phase.ROLLED_BACK,rollback_verified=True)
        a=append_operation_journal(rows,fail)
        b=append_operation_journal(rows,advance_daily_input_operation(op,Phase.FAILED,failure_code="TEST",failure_detail="b"))
        p=self.proof(rolled,a,EvidenceKind.FULL_WORKBOOK_ROLLBACK)
        self.audit(rolled,a,(p,))
        with self.assertRaises(VerifierAttestationError): self.audit(rolled,b,(p,))

    def test_bad_policy_scope_and_skipped_phase_are_refused(self):
        op=self.prepared
        proof=self.proof(op,(),EvidenceKind.PREPARED_SNAPSHOT)
        malformed=json.dumps(self.policy,indent=2).encode()
        with self.assertRaises(VerifierAttestationError):
            self.audit(op,(),(proof,),policy_bytes=malformed,independently_pinned_policy_sha256=digest(malformed))
        for change in ({"max_claim_seconds":True},{"valid_until_utc":"2026-11-25T10:05:00Z"},
                       {"grants":[]},{"revoked_key_ids":[KEY,KEY]}):
            old=self.policy.copy()
            self.policy.update(change)
            with self.assertRaises(VerifierAttestationError): self.audit(op,(),(proof,))
            self.policy=old
        self.policy["grants"].append(dict(self.policy["grants"][0],key_id="alias"))
        with self.assertRaises(VerifierAttestationError): self.audit(op,(),(proof,))
        self.policy["grants"].pop()
        from dataclasses import replace
        skipped=replace(op,phase=Phase.COMPLETE,revision=1)
        with self.assertRaises(VerifierAttestationError): self.audit(skipped,(),(proof,))

    def test_tomorrow_new_operation_requires_terminal_today_and_new_identity(self):
        day=self.prepared
        rows=append_operation_journal((),day)
        tomorrow=DailyInputOperation("tomorrow-op","c"*64,"2026-11-26")
        k=EvidenceKind.PREPARED_SNAPSHOT
        # The canonical prefix builder refuses new day while today is open.
        with self.assertRaises(ValueError): self.proof(tomorrow,rows,k)
        fail=advance_daily_input_operation(day,Phase.FAILED,failure_code="TEST")
        rows=append_operation_journal(rows,fail)
        terminal=advance_daily_input_operation(fail,Phase.ROLLED_BACK,rollback_verified=True)
        rows=append_operation_journal(rows,terminal)
        proof=self.proof(tomorrow,rows,k)
        self.assertEqual(self.audit(tomorrow,rows,(proof,)).operation_id,"tomorrow-op")
        reuse=DailyInputOperation(day.operation_id,"c"*64,"2026-11-26")
        with self.assertRaises(ValueError): self.proof(reuse,rows,k)

    def test_file_transport_exact_report_artifact_and_no_write(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from rehab_excel.daily_input_detached_evidence_files import audit_detached_phase_evidence_files
        with TemporaryDirectory() as d:
            root=Path(d).resolve()
            (root/"synthetic").mkdir()
            report,claim,artifact=self.proof(self.prepared,(),EvidenceKind.PREPARED_SNAPSHOT)
            files={"report.json":report+b"\n","claim.json":claim,"synthetic/test.bin":artifact}
            for p,raw in files.items(): (root/p).write_bytes(raw)
            policy=canonical(self.policy)
            args=dict(evidence_root=root,proof_locators=(("report.json","claim.json"),),
                operation=self.prepared,prior_rows=(),policy_bytes=policy,
                independently_pinned_policy_sha256=digest(policy),trusted_now_utc=NOW)
            result=audit_detached_phase_evidence_files(**args)
            self.assertEqual(result.phase,"PREPARED")
            self.assertEqual({p:(root/p).read_bytes() for p in files},files)
            for pair in (("../report.json","claim.json"),("report.json","report.json"),
                         ("./report.json","claim.json"),("synthetic//test.bin","claim.json")):
                with self.assertRaises(VerifierAttestationError):
                    audit_detached_phase_evidence_files(**{**args,"proof_locators":(pair,)})
            with self.assertRaises(VerifierAttestationError):
                audit_detached_phase_evidence_files(**{**args,"max_artifact_bytes":1})
            (root/"synthetic/test.bin").write_bytes(b"tampered")
            with self.assertRaises(VerifierAttestationError): audit_detached_phase_evidence_files(**args)
            (root/"synthetic/test.bin").write_bytes(artifact)
            (root/"report.json").write_bytes(report+b"\n\n")
            with self.assertRaises(VerifierAttestationError): audit_detached_phase_evidence_files(**args)
            (root/"report.json").write_bytes(report)
            try:
                (root/"alias.json").symlink_to(root/"report.json")
            except (OSError,NotImplementedError):
                pass
            else:
                with self.assertRaises(VerifierAttestationError):
                    audit_detached_phase_evidence_files(**{**args,"proof_locators":(("alias.json","claim.json"),)})

    def test_file_identity_handle_path_hardlink_and_mutation(self):
        import os
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from rehab_excel.daily_input_detached_evidence_files import _snapshot_path,_snapshot_fd,_read
        with TemporaryDirectory() as d:
            root=Path(d).resolve()
            original=root/"original.bin"
            original.write_bytes(b"abc")
            before=_snapshot_path(original)
            with original.open("rb") as stream:
                self.assertEqual(_snapshot_fd(stream.fileno()),before)
            self.assertEqual(_read(root,"original.bin",3)[1:],(before,b"abc"))
            alias=root/"alias.bin"
            os.link(original,alias)
            after_link=_snapshot_path(original)
            self.assertEqual(_snapshot_path(alias),after_link)
            self.assertEqual(after_link[:2],before[:2])
            different=root/"different.bin"
            different.write_bytes(b"abc")
            self.assertNotEqual(_snapshot_path(different)[:2],before[:2])
            original.write_bytes(b"abcd")
            self.assertNotEqual(_snapshot_path(original),after_link)
            with self.assertRaises(VerifierAttestationError): _read(root,"original.bin",3)

    def test_saved_phase_request_actual_prefix_and_external_reply(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from openpyxl import Workbook
        from rehab_excel.daily_input_journal import JOURNAL_SHEET,JOURNAL_HEADERS
        from rehab_excel.daily_input_phase_handoff import (
            build_saved_phase_request,bind_saved_phase_reports,audit_saved_phase_reply,
        )
        with TemporaryDirectory() as d:
            root=Path(d).resolve()
            rows=append_operation_journal((),self.prepared)
            op=advance_daily_input_operation(self.prepared,Phase.INPUT_AND_LEDGER_COMMITTED)
            kind=EvidenceKind.INPUT_AND_LEDGER_REOPEN
            wb=Workbook()
            ws=wb.create_sheet(JOURNAL_SHEET)
            ws.sheet_state="veryHidden"
            ws.protection.sheet=True
            ws.append(JOURNAL_HEADERS)
            for row in rows: ws.append(row)
            path=root/"checkpoint.xlsm"
            wb.save(path)
            wb.close()
            artifact=path.read_bytes()
            h=digest(artifact)
            args=dict(evidence_root=root,operation=op,expected_prior_rows=rows,
                      checkpoint_locator="checkpoint.xlsm",expected_checkpoint_sha256=h,
                      expected_artifacts=((kind,"checkpoint.xlsm",h),))
            request=build_saved_phase_request(**args)
            report,claim,_=self.proof(op,rows,kind,report_changes={"evidence_artifact":"checkpoint.xlsm","evidence_sha256":h})
            (root/"report.json").write_bytes(report+b"\n")
            (root/"claim.json").write_bytes(claim)
            bound=bind_saved_phase_reports(request_bytes=request,report_locators=("report.json",),**args)
            self.assertEqual(bound.request_sha256,digest(request))
            policy=canonical(self.policy)
            reply=dict(request_bytes=request,proof_locators=(("report.json","claim.json"),),
                policy_bytes=policy,independently_pinned_policy_sha256=digest(policy),trusted_now_utc=NOW,**args)
            result=audit_saved_phase_reply(**reply)
            self.assertEqual(result.phase,op.phase.value)
            self.assertEqual(path.read_bytes(),artifact)
            with self.assertRaises(VerifierAttestationError):
                audit_saved_phase_reply(**{**reply,"request_bytes":request+b"\n"})
            with self.assertRaises(VerifierAttestationError):
                build_saved_phase_request(**{**args,"expected_checkpoint_sha256":"0"*64})
            crossed=advance_daily_input_operation(op,Phase.PROJECTIONS_VERIFIED)
            with self.assertRaises(VerifierAttestationError):
                build_saved_phase_request(**{**args,"operation":crossed,
                  "expected_prior_rows":append_operation_journal(rows,op)})
            # Valid signature on another copy cannot silently substitute the
            # artifact locator or bytes requested by the parent owner.
            (root/"other.xlsm").write_bytes(artifact)
            with self.assertRaises(VerifierAttestationError):
                build_saved_phase_request(**{**args,"expected_artifacts":((kind,"other.xlsm",h),)})
            other_report,other_claim,_=self.proof(op,rows,kind,report_changes={"evidence_artifact":"other.xlsm","evidence_sha256":h})
            (root/"report.json").write_bytes(other_report)
            (root/"claim.json").write_bytes(other_claim)
            with self.assertRaises(VerifierAttestationError): audit_saved_phase_reply(**reply)
            (root/"report.json").write_bytes(report)
            (root/"claim.json").write_bytes(claim)
            path.write_bytes(artifact+b"unexpected")
            with self.assertRaises(VerifierAttestationError): audit_saved_phase_reply(**reply)

    def test_saved_handoff_pending_operator_dual_obligations(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from openpyxl import Workbook
        from rehab_excel.daily_input_journal import JOURNAL_HEADERS,JOURNAL_SHEET
        from rehab_excel.daily_input_phase_handoff import build_saved_phase_request,audit_saved_phase_reply
        with TemporaryDirectory() as d:
            root=Path(d).resolve()
            rows=append_operation_journal((),self.prepared)
            previous=self.prepared
            for phase in (Phase.INPUT_AND_LEDGER_COMMITTED,Phase.PROJECTIONS_VERIFIED,Phase.PENDING_OPERATOR_DECISION):
                previous=advance_daily_input_operation(previous,phase)
                rows=append_operation_journal(rows,previous)
            op=advance_daily_input_operation(previous,Phase.REPLACEMENTS_RESOLVED,operator_resolution="manual_completed")
            workbook=Workbook()
            ws=workbook.create_sheet(JOURNAL_SHEET);ws.sheet_state="veryHidden";ws.protection.sheet=True
            ws.append(JOURNAL_HEADERS)
            for row in rows: ws.append(row)
            path=root/"checkpoint.xlsm";workbook.save(path);workbook.close()
            h=digest(path.read_bytes())
            decision=b"test-only-explicit-decision"
            (root/"decision.json").write_bytes(decision)
            kinds=required_evidence_for_transition(previous,op)
            artifacts=((kinds[0],"decision.json",digest(decision)),(kinds[1],"checkpoint.xlsm",h))
            args=dict(evidence_root=root,operation=op,expected_prior_rows=rows,checkpoint_locator="checkpoint.xlsm",
                      expected_checkpoint_sha256=h,expected_artifacts=artifacts)
            request=build_saved_phase_request(**args)
            pairs=[]
            for i,(kind,loc,expected) in enumerate(artifacts):
                report,claim,_=self.proof(op,rows,kind,report_changes={"evidence_artifact":loc,"evidence_sha256":expected})
                rp,cp=f"report{i}.json",f"claim{i}.json"
                (root/rp).write_bytes(report);(root/cp).write_bytes(claim)
                pairs.append((rp,cp))
            policy=canonical(self.policy)
            reply=dict(request_bytes=request,proof_locators=tuple(reversed(pairs)),policy_bytes=policy,
                       independently_pinned_policy_sha256=digest(policy),trusted_now_utc=NOW,**args)
            self.assertEqual(len(audit_saved_phase_reply(**reply).report_sha256s),2)
            with self.assertRaises(VerifierAttestationError):
                audit_saved_phase_reply(**{**reply,"proof_locators":tuple(pairs[:1])})
            with self.assertRaises(VerifierAttestationError):
                build_saved_phase_request(**{**args,"expected_artifacts":artifacts[:1]})
