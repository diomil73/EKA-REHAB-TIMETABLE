"""Parent-owned, unpromoted DAILY_INPUT recovery candidate readback boundary.

This connects the existing ZIP-exact restore builder to an independent native
Excel read-only Journal reopen. It NEVER changes its inputs, executes VBA,
writes ROLLED_BACK, promotes a candidate or authorizes Apply. A trusted
snapshot receipt and real parent transaction are still necessary.

Any failure preserves a successfully built candidate for forensics. This is
a real reusable recovery *candidate verification* step, not a fictional phase
report or an operational rollback completion claim.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import (
    _read_journal, audit_restored_business_state_before_rollback,
)
from .daily_input_journal import decode_operation_journal
from .daily_input_operation import DailyInputOperationPhase
from .daily_input_rollback_candidate import build_rollback_candidate
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly


class RecoveryCoordinatorError(RuntimeError):
    """Sanitized fail-closed recovery candidate verification failure."""


@dataclass(frozen=True)
class VerifiedRecoveryCandidate:
    snapshot_sha256: str
    failed_workbook_sha256: str
    candidate_sha256: str
    verified_nonjournal_parts: int
    native_excel_version: str
    journal_revisions: int
    operation_id: str
    service_date: str
    failed_revision: int
    # Deliberately no operation_rolled_back / authorization field.


def prepare_verified_recovery_candidate(
    prepared_snapshot: str | Path,
    failed_workbook: str | Path,
    candidate_path: str | Path,
    *,
    expected_snapshot_sha256: str,
    excel_factory=None,
    require_vba: bool = True,
) -> VerifiedRecoveryCandidate:
    """Create one new unpromoted candidate and independently read its FAILED state.

    The caller must independently authenticate the snapshot receipt. Matching
    the caller-supplied digest is not a signature or evidence of receipt origin.
    """
    if type(require_vba) is not bool:
        raise RecoveryCoordinatorError("VBA requirement must be Boolean")
    try:
        # Refuse even a dangling symlink: exclusive creation through a
        # redirected output path would break forensic destination ownership.
        if Path(candidate_path).is_symlink():
            raise RecoveryCoordinatorError("Symlink recovery output refused")
        snapshot = Path(prepared_snapshot).resolve(strict=True)
        failed = Path(failed_workbook).resolve(strict=True)
        candidate = Path(candidate_path).resolve(strict=False)
    except (OSError, ValueError, TypeError):
        raise RecoveryCoordinatorError("Recovery path preflight failed") from None
    if (len({snapshot, failed, candidate}) != 3
            or any(path.suffix.casefold() != ".xlsm"
                   for path in (snapshot, failed, candidate))
            or not snapshot.is_file() or not failed.is_file()
            or candidate.exists() or not candidate.parent.is_dir()):
        raise RecoveryCoordinatorError("Distinct verified XLSM inputs and new output required")
    if not require_vba:
        if (not candidate.parent.name.startswith("DIOMIL_SYNTHETIC_ROLLBACK_")
                or not all(path.name.startswith("fictional-")
                           for path in (snapshot, failed, candidate))):
            raise RecoveryCoordinatorError(
                "Macro-free recovery is allowed only in isolated fictional fixtures"
            )
    if (type(expected_snapshot_sha256) is not str
            or len(expected_snapshot_sha256) != 64
            or any(char not in "0123456789abcdef"
                   for char in expected_snapshot_sha256)):
        raise RecoveryCoordinatorError("Prepared snapshot receipt is malformed")
    try:
        before_snapshot = file_sha256(snapshot)
        before_failed = file_sha256(failed)
        if before_snapshot != expected_snapshot_sha256:
            raise RecoveryCoordinatorError("Snapshot changed since receipt")
        prepared_rows = _read_journal(snapshot)
        failed_rows = _read_journal(failed)
        if not prepared_rows or prepared_rows[-1][2] != DailyInputOperationPhase.PREPARED.value:
            raise RecoveryCoordinatorError("Durable PREPARED snapshot evidence required")
        if not failed_rows or failed_rows[-1][2] != DailyInputOperationPhase.FAILED.value:
            raise RecoveryCoordinatorError("Durable FAILED journal evidence required")
        if failed_rows[:len(prepared_rows)] != prepared_rows:
            raise RecoveryCoordinatorError("FAILED history lost PREPARED source prefix")
        prepared_operations = decode_operation_journal(prepared_rows)
        failed_operations = decode_operation_journal(failed_rows)
        prepared_operation = prepared_operations[-1]
        failed_operation = failed_operations[-1]
        if (prepared_operation.operation_id != failed_operation.operation_id
                or prepared_operation.source_sha256 != failed_operation.source_sha256
                or prepared_operation.service_date != failed_operation.service_date
                or failed_operation.revision <= prepared_operation.revision):
            raise RecoveryCoordinatorError("Recovery operation identity or revision changed")
        # Verify BOTH source boundaries with fresh macro-disabled native Excel,
        # not just the reconstructed candidate. No source may change on reopen.
        prepared_native_version = verify_native_excel_readonly(
            snapshot, prepared_rows, excel_factory=excel_factory,
        )
        failed_native_version = verify_native_excel_readonly(
            failed, failed_rows, excel_factory=excel_factory,
        )
        if (type(prepared_native_version) is not str
                or not prepared_native_version.strip()
                or type(failed_native_version) is not str
                or not failed_native_version.strip()
                or file_sha256(snapshot) != before_snapshot
                or file_sha256(failed) != before_failed):
            raise RecoveryCoordinatorError("Independent source native readback differed")
        # No writes to snapshot or failed; builder exclusively creates candidate
        # and requires a durable PREPARED prefix and exact nonjournal package.
        # The macro-free mode is *only* for new filename-guarded fixtures.
        package_options = {} if require_vba else {"require_vba": False}
        built = build_rollback_candidate(
            snapshot, failed, candidate,
            expected_snapshot_sha256=expected_snapshot_sha256,
            **package_options,
        )
        verified = audit_restored_business_state_before_rollback(
            snapshot, candidate,
            expected_snapshot_sha256=expected_snapshot_sha256,
            **package_options,
        )
        native_version = verify_native_excel_readonly(
            candidate, failed_rows, excel_factory=excel_factory,
        )
        if (type(native_version) is not str or not native_version.strip()
                or built.candidate_path != candidate
                or built.source_snapshot_sha256 != before_snapshot
                or built.failed_workbook_sha256 != before_failed
                or built.nonjournal_parts_preserved != verified.checked_nonjournal_parts
                or verified.snapshot_sha256 != before_snapshot
                or verified.restored_sha256 != built.candidate_sha256
                or verified.restored_journal_revisions != len(failed_rows)
                or native_version != prepared_native_version
                or native_version != failed_native_version
                or file_sha256(candidate) != built.candidate_sha256
                or file_sha256(snapshot) != before_snapshot
                or file_sha256(failed) != before_failed):
            raise RecoveryCoordinatorError("Independent recovery candidate evidence differs")
        return VerifiedRecoveryCandidate(
            snapshot_sha256=before_snapshot,
            failed_workbook_sha256=before_failed,
            candidate_sha256=built.candidate_sha256,
            verified_nonjournal_parts=verified.checked_nonjournal_parts,
            native_excel_version=native_version,
            journal_revisions=len(failed_rows),
            operation_id=failed_operation.operation_id,
            service_date=failed_operation.service_date,
            failed_revision=failed_operation.revision,
        )
    except RecoveryCoordinatorError:
        raise
    except Exception:
        raise RecoveryCoordinatorError(
            "Recovery candidate build or independent readback rejected"
        ) from None
