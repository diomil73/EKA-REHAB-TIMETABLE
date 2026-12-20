"""Owner-to-independent-verifier request, bound to actual saved journal bytes.

Read-only. No signing key, default policy, trusted actor, phase append, Apply
or authorization. Normal forward phases after PREPARED only; recovery and new
PREPARED creation continue to use their distinct existing contracts.
"""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import json

from .daily_input_detached_attestation_audit import audit_detached_phase_evidence
from .daily_input_detached_evidence_files import _read,_path,_snapshot_path,_canonical_report,_directory
from .daily_input_full_rollback_audit import _read_journal
from .daily_input_journal import append_operation_journal,decode_operation_journal
from .daily_input_operation import DailyInputOperation,DailyInputOperationPhase
from .daily_input_phase_evidence import EvidenceKind,required_evidence_for_transition
from .daily_input_phase_verifier_contract import VERIFIER_CONTRACTS,decode_phase_verifier_report,validate_phase_verifier_report_binding
from .daily_input_verifier_attestation import VerifierAttestationError

SCHEMA="diomil-saved-phase-handoff-v1"
LIMIT=128*1024*1024


def _require(condition,message):
    if not condition:
        raise VerifierAttestationError(message)


def _canonical(value):
    return json.dumps(value,ensure_ascii=True,sort_keys=True,separators=(",",":"),allow_nan=False).encode("ascii")


def _digest(raw):
    return sha256(raw).hexdigest()


class _Evidence:
    def __init__(self,root):
        raw=Path(root).absolute()
        _require(all(_directory(p.lstat()) for p in (raw,*raw.parents)),"Linked evidence root")
        self.root=raw.resolve(strict=True)
        self.files={}
        self.identities={}

    def read(self,locator,limit=LIMIT):
        p,identity,data=_read(self.root,locator,limit)
        _require(identity[:2] not in self.identities or self.identities[identity[:2]]==locator,
                 "Evidence file alias refused")
        current=(p,identity,_digest(data))
        _require(locator not in self.files or self.files[locator]==current,"Evidence changed during handoff")
        self.files[locator]=current
        self.identities[identity[:2]]=locator
        return data

    def unchanged(self):
        _require(all(_path(self.root,loc)==p and _snapshot_path(p)==identity
                     for loc,(p,identity,digest) in self.files.items()),"Handoff evidence changed")


def _make_request(evidence,*,operation,expected_prior_rows,checkpoint_locator,expected_checkpoint_sha256,
                  expected_artifacts):
    _require(type(operation) is DailyInputOperation and type(expected_prior_rows) is tuple
             and type(expected_artifacts) is tuple,"Exact operation, prior journal and artifacts required")
    _require(operation.phase not in (DailyInputOperationPhase.PREPARED,DailyInputOperationPhase.FAILED,
            DailyInputOperationPhase.ROLLED_BACK),"Use the distinct preparation/recovery contract")
    _require(Path(checkpoint_locator).suffix.casefold()==".xlsm","Saved XLSM checkpoint required")
    checkpoint=evidence.read(checkpoint_locator)
    _require(_digest(checkpoint)==expected_checkpoint_sha256,"Saved owner checkpoint digest mismatch")
    # Read the journal from exactly the byte snapshot used for the digest.
    actual=_read_journal(BytesIO(checkpoint))
    _require(actual==expected_prior_rows and bool(actual),"Actual durable journal differs from expected prefix")
    previous=decode_operation_journal(actual)[-1]
    required=required_evidence_for_transition(previous,operation)
    proposed=append_operation_journal(actual,operation)
    _require(len(expected_artifacts)==len(required),"Incomplete phase artifact inventory")
    items={}
    for entry in expected_artifacts:
        _require(type(entry) is tuple and len(entry)==3,"Exact kind/locator/digest required")
        kind,locator,digest=entry
        _require(type(kind) is EvidenceKind and kind in required and kind not in items,"Unexpected phase artifact kind")
        content=evidence.read(locator)
        _require(_digest(content)==digest,"Expected artifact digest mismatch")
        contract=VERIFIER_CONTRACTS[kind]
        if contract.requires_native_excel:
            # For these forward phases the independently read native report
            # MUST cover the exact owner checkpoint, not an interchangeable
            # workbook with merely the same prior journal. Thus the signed
            # artifact hash also binds the saved owner checkpoint.
            _require(locator==checkpoint_locator and digest==expected_checkpoint_sha256,
                     "Native report must inspect exact saved owner checkpoint")
            _require(_read_journal(BytesIO(content))==actual,"Native artifact journal does not match durable prefix")
        items[kind]=dict(evidence_kind=kind.value,artifact=locator,sha256=digest,
                         verifier_id=contract.verifier_id,contract_version=contract.contract_version)
    evidence.unchanged()
    return _canonical(dict(schema=SCHEMA,operation_id=operation.operation_id,service_date=operation.service_date,
        source_workbook_sha256=operation.source_sha256,revision=operation.revision,phase=operation.phase.value,
        checkpoint=checkpoint_locator,checkpoint_sha256=expected_checkpoint_sha256,
        prior_journal_sha256=_digest(_canonical(actual)),candidate_journal_sha256=_digest(_canonical(proposed)),
        obligations=[items[k] for k in required])),previous


def build_saved_phase_request(*,evidence_root,operation,expected_prior_rows,checkpoint_locator,
                              expected_checkpoint_sha256,expected_artifacts):
    """Canonical unsigned request only; never claims native verification occurred."""
    try:
        request,_=_make_request(_Evidence(evidence_root),operation=operation,expected_prior_rows=expected_prior_rows,
            checkpoint_locator=checkpoint_locator,expected_checkpoint_sha256=expected_checkpoint_sha256,
            expected_artifacts=expected_artifacts)
        return request
    except (OSError,ValueError,TypeError,AttributeError,RuntimeError,KeyError) as exc:
        if isinstance(exc,VerifierAttestationError):
            raise
        raise VerifierAttestationError("Saved phase request rejected") from exc


def _read_reports(evidence,request,operation,previous,report_locators):
    obligations=json.loads(request)["obligations"]
    expected={o["evidence_kind"]:o for o in obligations}
    _require(type(report_locators) is tuple and len(report_locators)==len(expected)
             and len(set(report_locators))==len(report_locators),"Exact required report inventory")
    reports={}
    original_artifacts={o["artifact"] for o in obligations}|{json.loads(request)["checkpoint"]}
    for locator in report_locators:
        _require(locator not in original_artifacts,"Report overlaps owner checkpoint or evidence")
        raw=_canonical_report(evidence.read(locator,128*1024))
        report=decode_phase_verifier_report(raw)
        validate_phase_verifier_report_binding(report,operation,previous_operation=previous)
        kind=report.evidence_kind
        _require(kind in expected and kind not in reports,"Unexpected or duplicate report kind")
        item=expected[kind]
        _require((report.evidence_artifact,report.evidence_sha256)==(item["artifact"],item["sha256"]),
                 "Report does not bind requested artifact")
        artifact=evidence.read(report.evidence_artifact)
        _require(_digest(artifact)==report.evidence_sha256,"Report artifact changed")
        reports[kind]=(raw,report,artifact)
    _require(len({entry[1].report_id for entry in reports.values()})==len(expected),"Duplicate native report identity")
    return tuple(reports[o["evidence_kind"]] for o in obligations)


@dataclass(frozen=True)
class SavedPhaseReportBinding:
    request_sha256:str
    report_sha256s:tuple[str,...]


def bind_saved_phase_reports(*,request_bytes,evidence_root,operation,expected_prior_rows,checkpoint_locator,
                            expected_checkpoint_sha256,expected_artifacts,report_locators):
    """Bind actual report bytes to actual durable request; not a trusted receipt."""
    try:
        evidence=_Evidence(evidence_root)
        request,previous=_make_request(evidence,operation=operation,expected_prior_rows=expected_prior_rows,
            checkpoint_locator=checkpoint_locator,expected_checkpoint_sha256=expected_checkpoint_sha256,
            expected_artifacts=expected_artifacts)
        _require(type(request_bytes) is bytes and request_bytes==request,"Saved request differs")
        reports=_read_reports(evidence,request,operation,previous,report_locators)
        evidence.unchanged()
        return SavedPhaseReportBinding(_digest(request),tuple(item[1].report_sha256 for item in reports))
    except (OSError,ValueError,TypeError,AttributeError,RuntimeError,KeyError) as exc:
        if isinstance(exc,VerifierAttestationError):
            raise
        raise VerifierAttestationError("Saved phase report binding rejected") from exc


def audit_saved_phase_reply(*,request_bytes,evidence_root,operation,expected_prior_rows,checkpoint_locator,
                            expected_checkpoint_sha256,expected_artifacts,proof_locators,policy_bytes,
                            independently_pinned_policy_sha256,trusted_now_utc):
    """Audit external replies on same saved prefix. Never authorize/stage journal."""
    try:
        evidence=_Evidence(evidence_root)
        request,previous=_make_request(evidence,operation=operation,expected_prior_rows=expected_prior_rows,
            checkpoint_locator=checkpoint_locator,expected_checkpoint_sha256=expected_checkpoint_sha256,
            expected_artifacts=expected_artifacts)
        _require(type(request_bytes) is bytes and request_bytes==request,"Saved request differs")
        _require(type(proof_locators) is tuple and all(type(p) is tuple and len(p)==2 for p in proof_locators),
                 "Exact report/claim file pairs required")
        report_locators=tuple(p[0] for p in proof_locators)
        reports=_read_reports(evidence,request,operation,previous,report_locators)
        by_kind={}
        for report_loc,claim_loc in proof_locators:
            _require(claim_loc not in evidence.files,"Claim overlaps prior evidence or envelope")
            raw=_canonical_report(evidence.read(report_loc,128*1024))
            report=decode_phase_verifier_report(raw)
            by_kind[report.evidence_kind]=evidence.read(claim_loc,128*1024)
        proofs=tuple((raw,by_kind[report.evidence_kind],artifact) for raw,report,artifact in reports)
        audit=audit_detached_phase_evidence(operation=operation,prior_rows=expected_prior_rows,proofs=proofs,
            policy_bytes=policy_bytes,independently_pinned_policy_sha256=independently_pinned_policy_sha256,
            trusted_now_utc=trusted_now_utc)
        evidence.unchanged()
        return audit
    except (OSError,ValueError,TypeError,AttributeError,RuntimeError,KeyError) as exc:
        if isinstance(exc,VerifierAttestationError):
            raise
        raise VerifierAttestationError("Saved phase reply rejected") from exc
