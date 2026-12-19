"""Retain and independently audit operation-bound failure evidence.

A FAILED report is not rollback success or authority. Retain the actual failed
artifact even if Excel cannot reopen it; verify the separate prior journal
checkpoint, not a purported valid workbook invented out of corrupt bytes.
"""
from datetime import datetime, timezone
from hashlib import sha256
import json
import os
from pathlib import Path

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import _read_journal
from .daily_input_journal import decode_operation_journal
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase as Phase
from .daily_input_phase_evidence import EvidenceKind, required_evidence_for_transition
from .daily_input_phase_verifier_contract import (
    VERIFIER_CONTRACTS, create_phase_verifier_report, decode_phase_verifier_report,
)


class FailurePhaseEvidenceError(RuntimeError):
    """Failure evidence incomplete or changed; retain all files."""


def _canonical(value):
    return json.dumps(value,ensure_ascii=True,allow_nan=False,sort_keys=True,separators=(",",":"))


def retain_failure_diagnostic_report(
    prior_checkpoint, retained_artifact, *, previous_operation, operation,
    evidence_root, diagnostic_path, report_path, report_id,
):
    """Capture and verify the actual retained artifact and the legal failure.

    The diagnostic stores a digest of failure detail rather than repeating
    raw exception text. The prior checkpoint must be separately authenticated
    by the future owner. No native Excel launch, mutation, or deletion here.
    """
    if (type(previous_operation) is not DailyInputOperation or type(operation) is not DailyInputOperation
            or operation.phase != Phase.FAILED
            or required_evidence_for_transition(previous_operation,operation)!=(EvidenceKind.FAILURE_DIAGNOSTIC,)):
        raise FailurePhaseEvidenceError("Expected legal FAILED transition")
    root=Path(evidence_root).resolve(strict=True)
    raw=tuple(Path(p) for p in (prior_checkpoint,retained_artifact,diagnostic_path,report_path))
    if any(p.is_symlink() for p in raw):
        raise FailurePhaseEvidenceError("Symbolic link failure evidence refused")
    prior,retained,diagnostic,output=(p.resolve() for p in raw)
    for path in (prior,retained,diagnostic,output):
        path.relative_to(root)
    if (len({prior,retained,diagnostic,output})!=4 or prior.samefile(retained)
            or prior.suffix.casefold()!=".xlsm" or not retained.is_file()
            or diagnostic.exists() or output.exists()
            or not diagnostic.parent.is_dir() or not output.parent.is_dir()):
        raise FailurePhaseEvidenceError("Distinct prior, retained and new diagnostic/report paths required")
    before=file_sha256(prior)
    failed_hash=file_sha256(retained)
    history=decode_operation_journal(_read_journal(prior))
    if not history or history[-1]!=previous_operation:
        raise FailurePhaseEvidenceError("Prior journal does not match failing operation")
    record={
        "schema":"diomil-failure-diagnostic-v1",
        "operation_id":operation.operation_id,"source_workbook_sha256":operation.source_sha256,
        "service_date":operation.service_date,"journal_revision":operation.revision,
        "journal_phase":operation.phase.value,"failure_code":operation.failure_code,
        "failure_detail_sha256":sha256(operation.failure_detail.encode("utf-8")).hexdigest(),
        "prior_checkpoint":prior.relative_to(root).as_posix(),"prior_checkpoint_sha256":before,
        "retained_artifact":retained.relative_to(root).as_posix(),"retained_artifact_sha256":failed_hash,
    }
    canonical=_canonical(record).encode("ascii")
    with diagnostic.open("xb") as out:
        out.write(canonical)
        out.flush()
        os.fsync(out.fileno())
    # Reopen actual exact diagnostic bytes, prior journal and retained artifact.
    if (diagnostic.read_bytes()!=canonical or file_sha256(prior)!=before
            or file_sha256(retained)!=failed_hash
            or decode_operation_journal(_read_journal(prior))[-1]!=previous_operation):
        raise FailurePhaseEvidenceError("Failure diagnostic evidence changed")
    contract=VERIFIER_CONTRACTS[EvidenceKind.FAILURE_DIAGNOSTIC]
    report=create_phase_verifier_report(
        report_id=report_id,operation_id=operation.operation_id,
        source_workbook_sha256=operation.source_sha256,service_date=operation.service_date,
        journal_revision=operation.revision,journal_phase=operation.phase.value,
        evidence_kind=contract.evidence_kind.value,verifier_id=contract.verifier_id,
        contract_version=contract.contract_version,verification_method=contract.verification_method,
        verification_result="VERIFIED",evidence_artifact=diagnostic.relative_to(root).as_posix(),
        evidence_sha256=sha256(canonical).hexdigest(),inspected_scope=list(contract.required_scope),
        native_excel_version=None,package_audit_sha256=None,prepared_snapshot_sha256=None,
        verified_at_utc=datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00","Z"),
    )
    with output.open("x",encoding="utf-8",newline="\n") as out:
        out.write(report.to_json()+"\n")
        out.flush()
        os.fsync(out.fileno())
    if (decode_phase_verifier_report(output.read_text(encoding="utf-8").strip())!=report
            or file_sha256(prior)!=before or file_sha256(retained)!=failed_hash
            or file_sha256(diagnostic)!=report.evidence_sha256):
        raise FailurePhaseEvidenceError("Published failure evidence changed")
    return report
