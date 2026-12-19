"""Read-only operator-resolution artifact audit. Never authenticates the operator.

The resolution marker alone cannot prove that the exact pending targets were
reviewed. Reopen canonical artifacts and bind to the prior pending report.
An authenticated actor and verifier remain independent prerequisites.
"""
from datetime import datetime, timezone
from pathlib import Path
import os

from .authoritative_commit import file_sha256
from .daily_input_operator_resolution import (
    read_operator_resolution_artifact, validate_operator_resolution_binding,
)
from .daily_input_pending_decision_inventory import read_pending_decision_inventory_artifact
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase as Phase
from .daily_input_phase_evidence import EvidenceKind, required_evidence_for_transition
from .daily_input_phase_verifier_contract import (
    DailyInputPhaseVerifierReport, VERIFIER_CONTRACTS, create_phase_verifier_report,
    decode_phase_verifier_report,
)


class OperatorResolutionPhaseError(RuntimeError):
    """Missing, changed or inconsistent decision evidence."""


def create_operator_resolution_phase_report(
    pending_workbook, inventory_path, decision_path, *,
    previous_operation, operation, pending_report, evidence_root, report_path, report_id,
):
    """Audit the existing explicit decision record; never create a decision."""
    if (type(previous_operation) is not DailyInputOperation
            or type(operation) is not DailyInputOperation
            or type(pending_report) is not DailyInputPhaseVerifierReport
            or previous_operation.phase != Phase.PENDING_OPERATOR_DECISION
            or operation.phase != Phase.REPLACEMENTS_RESOLVED
            or required_evidence_for_transition(previous_operation,operation) != (
                EvidenceKind.OPERATOR_RESOLUTION,EvidenceKind.REPLACEMENTS_REOPEN)):
        raise OperatorResolutionPhaseError("Expected explicit pending-to-resolved transition")
    root = Path(evidence_root).resolve(strict=True)
    raw = tuple(Path(p) for p in (pending_workbook,inventory_path,decision_path,report_path))
    if any(p.is_symlink() for p in raw):
        raise OperatorResolutionPhaseError("Symbolic link evidence refused")
    book, inv_path, record_path, output = (p.resolve() for p in raw)
    for p in (book,inv_path,record_path,output):
        p.relative_to(root)
    if (len({book,inv_path,record_path,output})!=4 or not root.is_dir()
            or book.suffix.casefold()!=".xlsm" or output.exists() or not output.parent.is_dir()):
        raise OperatorResolutionPhaseError("Distinct evidence files and new report required")
    inventory, inv_art = read_pending_decision_inventory_artifact(evidence_root=root,artifact_path=inv_path)
    decision, record_art = read_operator_resolution_artifact(evidence_root=root,artifact_path=record_path)
    validate_operator_resolution_binding(decision,previous_operation,operation,inventory)

    # Report shape and binding only; no positive authorization is inferred.
    pending_contract=VERIFIER_CONTRACTS[EvidenceKind.PENDING_DECISION_INVENTORY]
    if (decode_phase_verifier_report(pending_report.to_json()) != pending_report
            or pending_report.evidence_kind != pending_contract.evidence_kind.value
            or pending_report.verifier_id != pending_contract.verifier_id
            or pending_report.contract_version != pending_contract.contract_version
            or pending_report.verification_method != pending_contract.verification_method
            or pending_report.inspected_scope != pending_contract.required_scope
            or not pending_report.native_excel_version
            or pending_report.verification_result != "VERIFIED"
            or pending_report.operation_id != previous_operation.operation_id
            or pending_report.source_workbook_sha256 != previous_operation.source_sha256
            or pending_report.service_date != previous_operation.service_date
            or pending_report.journal_revision != previous_operation.revision
            or pending_report.journal_phase != previous_operation.phase.value
            or pending_report.evidence_artifact != inv_art.artifact_locator
            or pending_report.evidence_sha256 != inv_art.artifact_sha256
            or file_sha256(book) != inventory.evidence_workbook_sha256):
        raise OperatorResolutionPhaseError("Pending native report or workbook does not bind to decision")
    if (file_sha256(inv_path)!=inv_art.artifact_sha256 or file_sha256(record_path)!=record_art.artifact_sha256):
        raise OperatorResolutionPhaseError("Decision artifacts changed during audit")
    contract=VERIFIER_CONTRACTS[EvidenceKind.OPERATOR_RESOLUTION]
    report=create_phase_verifier_report(
        report_id=report_id,operation_id=operation.operation_id,
        source_workbook_sha256=operation.source_sha256,service_date=operation.service_date,
        journal_revision=operation.revision,journal_phase=operation.phase.value,
        evidence_kind=contract.evidence_kind.value,verifier_id=contract.verifier_id,
        contract_version=contract.contract_version,verification_method=contract.verification_method,
        verification_result="VERIFIED",evidence_artifact=record_art.artifact_locator,
        evidence_sha256=record_art.artifact_sha256,inspected_scope=list(contract.required_scope),
        native_excel_version=None,package_audit_sha256=None,prepared_snapshot_sha256=None,
        verified_at_utc=datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00","Z"),
    )
    with output.open("x",encoding="utf-8",newline="\n") as out:
        out.write(report.to_json()+"\n")
        out.flush()
        os.fsync(out.fileno())
    if (decode_phase_verifier_report(output.read_text(encoding="utf-8").strip())!=report
            or file_sha256(inv_path)!=inv_art.artifact_sha256
            or file_sha256(record_path)!=record_art.artifact_sha256
            or file_sha256(book)!=inventory.evidence_workbook_sha256):
        raise OperatorResolutionPhaseError("Published resolution evidence changed")
    return report
