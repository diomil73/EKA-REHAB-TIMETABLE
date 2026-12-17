"""Non-authorizing applied-archive phase report from independent native readback.

Only publishes an evidence envelope. No attestation trust root, journal write,
Apply permission, COMPLETE or operational rollback may follow from its return.
"""
from __future__ import annotations

from datetime import date, datetime, timezone
from pathlib import Path
import os

from .authoritative_commit import file_sha256
from .daily_input_applied_archive import AppliedArchiveUpdate
from .daily_input_applied_archive_native import (
    AppliedArchiveNativeReadbackError, verify_applied_archive_native_readonly,
)
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from .daily_input_phase_evidence import (
    EvidenceKind, PhaseEvidenceContractError, required_evidence_for_transition,
)
from .daily_input_phase_verifier_contract import (
    VERIFIER_CONTRACTS, DailyInputPhaseVerifierReport,
    PhaseVerifierContractError, create_phase_verifier_report,
)


class AppliedArchivePhaseReportAdapterError(RuntimeError):
    """Sanitized applied-archive report validation or publication failure."""


def create_applied_archive_phase_report(
    workbook_path: str | Path, *,
    previous_operation: DailyInputOperation,
    operation: DailyInputOperation,
    expected_update: AppliedArchiveUpdate,
    evidence_root: str | Path,
    report_path: str | Path,
    report_id: str,
    excel_factory=None,
) -> DailyInputPhaseVerifierReport:
    """Bind a caller-preflighted archive plan to an independent saved readback."""
    if (type(previous_operation) is not DailyInputOperation
            or type(operation) is not DailyInputOperation
            or type(expected_update) is not AppliedArchiveUpdate):
        raise AppliedArchivePhaseReportAdapterError("Exact operation and archive plan required")
    try:
        requirements = required_evidence_for_transition(previous_operation, operation)
        service_date = date.fromisoformat(operation.service_date)
    except (ValueError, PhaseEvidenceContractError):
        raise AppliedArchivePhaseReportAdapterError("Invalid archive phase transition") from None
    if (operation.phase != DailyInputOperationPhase.APPLIED_ARCHIVE_VERIFIED
            or requirements != (EvidenceKind.APPLIED_ARCHIVE_REOPEN,)
            or service_date not in {grid.service_date for grid in expected_update.after}):
        raise AppliedArchivePhaseReportAdapterError("Applied archive not bound to operation date")
    if type(report_id) is not str or not report_id.strip():
        raise AppliedArchivePhaseReportAdapterError("Report ID required")
    try:
        root = Path(evidence_root).resolve(strict=True)
        source = Path(workbook_path).resolve(strict=True)
        output = Path(report_path).resolve(strict=False)
        locator = source.relative_to(root).as_posix()
        output.relative_to(root)
    except (OSError, ValueError):
        raise AppliedArchivePhaseReportAdapterError("Evidence paths invalid") from None
    if (not root.is_dir() or not source.is_file()
            or source.suffix.casefold() != ".xlsm"
            or not locator or output == source or output.exists()
            or not output.parent.is_dir()):
        raise AppliedArchivePhaseReportAdapterError("Evidence source or report destination invalid")

    before_sha = file_sha256(source)
    try:
        result = verify_applied_archive_native_readonly(
            source, expected_update=expected_update, excel_factory=excel_factory,
        )
    except AppliedArchiveNativeReadbackError:
        raise AppliedArchivePhaseReportAdapterError("Archive native readback rejected") from None
    if (result.workbook_sha256 != before_sha
            or file_sha256(source) != before_sha
            or result.archive_dates != len(expected_update.after)
            or result.archive_rows != len(expected_update.expected_rows)
            or type(result.native_excel_version) is not str
            or not result.native_excel_version.strip()):
        raise AppliedArchivePhaseReportAdapterError("Archive verifier metadata differs")

    contract = VERIFIER_CONTRACTS[EvidenceKind.APPLIED_ARCHIVE_REOPEN]
    timestamp = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    try:
        report = create_phase_verifier_report(
            report_id=report_id,
            operation_id=operation.operation_id,
            source_workbook_sha256=operation.source_sha256,
            service_date=operation.service_date,
            journal_revision=operation.revision,
            journal_phase=operation.phase.value,
            evidence_kind=EvidenceKind.APPLIED_ARCHIVE_REOPEN.value,
            verifier_id=contract.verifier_id,
            contract_version=contract.contract_version,
            verification_method=contract.verification_method,
            verification_result="VERIFIED",
            evidence_artifact=locator,
            evidence_sha256=before_sha,
            inspected_scope=list(contract.required_scope),
            native_excel_version=result.native_excel_version,
            package_audit_sha256=None,
            prepared_snapshot_sha256=None,
            verified_at_utc=timestamp,
        )
    except PhaseVerifierContractError:
        raise AppliedArchivePhaseReportAdapterError("Archive phase report schema rejected") from None
    try:
        with output.open("x", encoding="utf-8", newline="\n") as handle:
            handle.write(report.to_json() + "\n")
            handle.flush()
            os.fsync(handle.fileno())
    except FileExistsError:
        raise AppliedArchivePhaseReportAdapterError("Archive phase report already exists") from None
    except OSError:
        try:
            output.unlink(missing_ok=True)
        except OSError:
            pass
        raise AppliedArchivePhaseReportAdapterError("Archive phase report publication failed") from None
    return report
