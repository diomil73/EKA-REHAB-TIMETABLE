"""Report-only FULL_WORKBOOK_ROLLBACK adapter over strict independent readbacks.

A report is diagnostic evidence, not independent trust attestation, journal
authorization, workbook promotion or operational VBA rollback implementation.
"""
from __future__ import annotations

from dataclasses import asdict
from datetime import datetime, timezone
from hashlib import sha256
import json
import os
from pathlib import Path

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import (
    FullRollbackAuditError, audit_full_workbook_rollback, _read_journal,
)
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from .daily_input_phase_evidence import (
    EvidenceKind, PhaseEvidenceContractError, required_evidence_for_transition,
)
from .daily_input_phase_verifier_contract import (
    VERIFIER_CONTRACTS, DailyInputPhaseVerifierReport,
    PhaseVerifierContractError, create_phase_verifier_report,
)
from .daily_input_journal import decode_operation_journal
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly


class FullRollbackPhaseReportError(RuntimeError):
    """Sanitized failure in a non-authorizing full rollback report."""


def create_full_rollback_phase_report(
    prepared_snapshot: str | Path,
    restored_workbook: str | Path,
    *,
    previous_operation: DailyInputOperation,
    operation: DailyInputOperation,
    expected_snapshot_sha256: str,
    evidence_root: str | Path,
    report_path: str | Path,
    report_id: str,
    excel_factory=None,
) -> DailyInputPhaseVerifierReport:
    """Compare exact nonjournal package bytes and fresh native read-only Excel.

    Snapshot must be the caller's prior separately verified PREPARED boundary.
    The digest supplied here does NOT authenticate its provenance.
    """
    if (type(previous_operation) is not DailyInputOperation
            or type(operation) is not DailyInputOperation):
        raise FullRollbackPhaseReportError("Exact operation types required")
    try:
        obligation = required_evidence_for_transition(previous_operation, operation)
    except PhaseEvidenceContractError:
        raise FullRollbackPhaseReportError("Illegal operation rollback transition") from None
    if (obligation != (EvidenceKind.FULL_WORKBOOK_ROLLBACK,)
            or previous_operation.phase != DailyInputOperationPhase.FAILED
            or operation.phase != DailyInputOperationPhase.ROLLED_BACK):
        raise FullRollbackPhaseReportError("Expected FAILED to ROLLED_BACK transition")
    if type(report_id) is not str or not report_id.strip():
        raise FullRollbackPhaseReportError("Report identity required")
    if (type(expected_snapshot_sha256) is not str
            or len(expected_snapshot_sha256) != 64
            or any(c not in "0123456789abcdef" for c in expected_snapshot_sha256)):
        raise FullRollbackPhaseReportError("Snapshot receipt digest malformed")
    try:
        root = Path(evidence_root).resolve(strict=True)
        snapshot = Path(prepared_snapshot).resolve(strict=True)
        restored = Path(restored_workbook).resolve(strict=True)
        output = Path(report_path).resolve(strict=False)
        locator = restored.relative_to(root).as_posix()
        snapshot.relative_to(root)
        output.relative_to(root)
    except (OSError, ValueError):
        raise FullRollbackPhaseReportError("Evidence files must be inside root") from None
    if (not root.is_dir() or not snapshot.is_file() or not restored.is_file()
            or snapshot == restored or output in (snapshot, restored)
            or not locator or output.exists() or not output.parent.is_dir()
            or snapshot.suffix.casefold() != ".xlsm"
            or restored.suffix.casefold() != ".xlsm"):
        raise FullRollbackPhaseReportError("Missing or overlapping rollback evidence files")
    snapshot_hash = file_sha256(snapshot)
    restored_hash = file_sha256(restored)
    if snapshot_hash != expected_snapshot_sha256:
        raise FullRollbackPhaseReportError("Prepared snapshot bytes changed")
    try:
        audit = audit_full_workbook_rollback(
            snapshot, restored,
            expected_snapshot_sha256=expected_snapshot_sha256,
        )
        history = _read_journal(restored)
        operations = decode_operation_journal(history)
        if (not operations or operations[-1] != operation
                or len(operations) < 2 or operations[-2] != previous_operation):
            raise FullRollbackPhaseReportError("Restored journal operation identity mismatch")
        native_version = verify_native_excel_readonly(
            restored, history, excel_factory=excel_factory,
        )
        if (file_sha256(snapshot) != snapshot_hash
                or file_sha256(restored) != restored_hash
                or audit.snapshot_sha256 != snapshot_hash
                or audit.restored_sha256 != restored_hash
                or not native_version):
            raise FullRollbackPhaseReportError("Rollback readback or source digest differed")
    except FullRollbackPhaseReportError:
        raise
    except Exception:
        raise FullRollbackPhaseReportError("Independent rollback readback failed") from None
    contract = VERIFIER_CONTRACTS[EvidenceKind.FULL_WORKBOOK_ROLLBACK]
    canonical_audit = json.dumps(
        asdict(audit), sort_keys=True, separators=(",", ":"), ensure_ascii=True,
    ).encode("ascii")
    package_digest = sha256(b"diomil-full-rollback-audit-v1:" + canonical_audit).hexdigest()
    timestamp = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    try:
        report = create_phase_verifier_report(
            report_id=report_id,
            operation_id=operation.operation_id,
            source_workbook_sha256=operation.source_sha256,
            service_date=operation.service_date,
            journal_revision=operation.revision,
            journal_phase=operation.phase.value,
            evidence_kind=EvidenceKind.FULL_WORKBOOK_ROLLBACK.value,
            verifier_id=contract.verifier_id,
            contract_version=contract.contract_version,
            verification_method=contract.verification_method,
            verification_result="VERIFIED",
            evidence_artifact=locator,
            evidence_sha256=restored_hash,
            inspected_scope=list(contract.required_scope),
            native_excel_version=str(native_version),
            package_audit_sha256=package_digest,
            prepared_snapshot_sha256=snapshot_hash,
            verified_at_utc=timestamp,
        )
    except PhaseVerifierContractError:
        raise FullRollbackPhaseReportError("Rollback phase report contract rejected") from None
    try:
        with output.open("x", encoding="utf-8", newline="\n") as stream:
            stream.write(report.to_json() + "\n")
            stream.flush()
            os.fsync(stream.fileno())
    except FileExistsError:
        raise FullRollbackPhaseReportError("Rollback report output already exists") from None
    except OSError:
        try:
            output.unlink(missing_ok=True)
        except OSError:
            pass
        raise FullRollbackPhaseReportError("Rollback report could not be published") from None
    return report
