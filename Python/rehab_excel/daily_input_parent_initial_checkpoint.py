"""Parent-owned INITIAL phase checkpoint for the routed H10 transaction.

After the parent runs the in-memory mixed CHANGE/PATCH worker, preserve its
state with SaveCopyAs (not Save of the active workbook). Independently compare
the checkpoint to the durable PREPARED source facts, then run the canonical
native business verifiers on that exact checkpoint. Never derive expected
business values only from the changed workbook.

No promotion, journal append, trust attestation, gate change, VBA installation
or production acceptance is performed here. The exact saved checkpoint is
a candidate input to the later evidence-authorized phase/replacement owner.
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import date
from pathlib import Path
from uuid import uuid4

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import _package_members, _read_journal
from .daily_input_journal import decode_operation_journal, JOURNAL_SHEET
from .daily_input_journal_sheet import read_native_journal_rows
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase as Phase
from .daily_input_projection_preflight import (
    DailyInputProjectionPreflight, build_daily_input_projection_preflight,
)
from .daily_input_projection_preflight_native import (
    DailyInputProjectionPreflightNativeReadback,
    verify_daily_input_projection_preflight_native_readonly,
)
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly


class ParentInitialCheckpointError(RuntimeError):
    """Fail closed; retain every existing and newly captured artifact."""


@dataclass(frozen=True)
class VerifiedParentInitialCheckpoint:
    prepared_snapshot: Path
    snapshot_sha256: str
    checkpoint_path: Path
    checkpoint_sha256: str
    operation: DailyInputOperation
    prior_rows: tuple = field(repr=False)
    readback: DailyInputProjectionPreflightNativeReadback = field(repr=False)
    # This is not a trusted attestation or permission to apply replacements.


def _bind_same_initial_facts(
    earlier: DailyInputProjectionPreflight, later: DailyInputProjectionPreflight,
) -> DailyInputProjectionPreflight:
    """Compare all canonical source facts, layout and expected projections.

    Rebind ONLY the two workbook digests after semantic equality is established.
    The returned expected values originate from the earlier immutable snapshot,
    not the candidate being verified.
    """
    if type(earlier) is not DailyInputProjectionPreflight or type(later) is not DailyInputProjectionPreflight:
        raise ParentInitialCheckpointError("Invalid source preflight")
    rebound = replace(
        earlier,
        source_workbook_sha256=later.source_workbook_sha256,
        expected_therapist_grid=replace(
            earlier.expected_therapist_grid,
            source_workbook_sha256=later.source_workbook_sha256,
        ),
    )
    if rebound != later:
        raise ParentInitialCheckpointError("Initial checkpoint source facts or layout changed")
    return rebound


def verify_parent_initial_checkpoint(
    prepared_snapshot: str | Path, checkpoint_path: str | Path, *,
    operation: DailyInputOperation, expected_snapshot_sha256: str,
    baseline_date: date, approved_shared_memberships: tuple = (), allow_empty_day: bool = False,
    allow_reconciliation_pending: bool = False,
    source_excel_factory=None, input_ledger_excel_factory=None,
    master_excel_factory=None, therapist_excel_factory=None,
    journal_excel_factory=None,
) -> VerifiedParentInitialCheckpoint:
    """Verify an existing staged checkpoint read-only against PREPARED evidence."""
    try:
        if type(operation) is not DailyInputOperation or operation.phase != Phase.PREPARED or operation.revision != 0:
            raise ParentInitialCheckpointError("Exact PREPARED operation required")
        day = date.fromisoformat(operation.service_date)
        if day.isoformat() != operation.service_date:
            raise ParentInitialCheckpointError("Canonical operation date required")
        raw = (Path(prepared_snapshot), Path(checkpoint_path))
        if any(p.is_symlink() for p in raw):
            raise ParentInitialCheckpointError("Symbolic link evidence refused")
        snapshot, checkpoint = (p.resolve(strict=True) for p in raw)
        if (snapshot == checkpoint or snapshot.samefile(checkpoint)
                or any(not p.is_file() or p.suffix.casefold() != ".xlsm"
                       for p in (snapshot, checkpoint))):
            raise ParentInitialCheckpointError("Distinct existing XLSM files required")
        before_snapshot = file_sha256(snapshot)
        before_checkpoint = file_sha256(checkpoint)
        if before_snapshot != expected_snapshot_sha256:
            raise ParentInitialCheckpointError("PREPARED snapshot receipt differs")
        prior = _read_journal(snapshot)
        history = decode_operation_journal(prior)
        if not history or history[-1] != operation or _read_journal(checkpoint) != prior:
            raise ParentInitialCheckpointError("Initial stage changed journal history or operation identity")
        # These are genuine H10-style VBA packages; do not silently allow
        # macro-free source evidence or a changed VBA payload.
        before_parts, _ = _package_members(snapshot, require_vba=True)
        after_parts, _ = _package_members(checkpoint, require_vba=True)
        vba_names = {n for n in before_parts if n.casefold().endswith((".bin", ".vba"))}
        after_vba = {n for n in after_parts if n.casefold().endswith((".bin", ".vba"))}
        if vba_names != after_vba or any(before_parts[n] != after_parts[n] for n in vba_names):
            raise ParentInitialCheckpointError("Initial stage changed binary workbook resources")
        args = dict(service_date=day, baseline_date=baseline_date,
                    approved_shared_memberships=approved_shared_memberships,
                    **({"allow_empty_day": True} if allow_empty_day else {}),
                    **({"allow_reconciliation_pending": True} if allow_reconciliation_pending else {}))
        earlier = build_daily_input_projection_preflight(snapshot, **args)
        later = build_daily_input_projection_preflight(checkpoint, **args)
        if (earlier.source_workbook_sha256 != before_snapshot
                or later.source_workbook_sha256 != before_checkpoint):
            raise ParentInitialCheckpointError("Preflight snapshot digest mismatch")
        rebound = _bind_same_initial_facts(earlier, later)
        # Native readback of source journal and candidate journal is separate
        # from verification of input+ledger and full projections.
        old_version = verify_native_excel_readonly(snapshot, prior, excel_factory=journal_excel_factory)
        new_version = verify_native_excel_readonly(checkpoint, prior, excel_factory=journal_excel_factory)
        if not isinstance(old_version, str) or not old_version.strip() or old_version != new_version:
            raise ParentInitialCheckpointError("Native journal readback version mismatch")
        result = verify_daily_input_projection_preflight_native_readonly(
            checkpoint, preflight=rebound, source_excel_factory=source_excel_factory,
            input_ledger_excel_factory=input_ledger_excel_factory,
            master_excel_factory=master_excel_factory,
            therapist_excel_factory=therapist_excel_factory,
        )
        if (type(result) is not DailyInputProjectionPreflightNativeReadback
                or result.preflight != rebound
                or result.source_workbook_sha256 != before_checkpoint
                or result.service_date != day
                or file_sha256(snapshot) != before_snapshot
                or file_sha256(checkpoint) != before_checkpoint):
            raise ParentInitialCheckpointError("Independent initial checkpoint evidence changed")
        return VerifiedParentInitialCheckpoint(
            snapshot, before_snapshot, checkpoint, before_checkpoint, operation, prior, result,
        )
    except ParentInitialCheckpointError:
        raise
    except Exception:
        raise ParentInitialCheckpointError("Initial checkpoint verification failed") from None


def capture_parent_initial_checkpoint(
    workbook, prepared_snapshot: str | Path, evidence_root: str | Path, *,
    operation: DailyInputOperation, expected_snapshot_sha256: str,
    baseline_date: date, approved_shared_memberships: tuple = (), allow_empty_day: bool = False,
    allow_reconciliation_pending: bool = False,
    source_excel_factory=None, input_ledger_excel_factory=None,
    master_excel_factory=None, therapist_excel_factory=None,
    journal_excel_factory=None,
) -> VerifiedParentInitialCheckpoint:
    """Parent owns a new SaveCopyAs checkpoint after the initial in-memory stage.

    A new exclusively created directory prevents overwriting any earlier
    evidence. The active workbook and durable PREPARED snapshot stay untouched.
    Failure never triggers another Save, deletion or a rollback claim.
    """
    try:
        if type(operation) is not DailyInputOperation or operation.phase != Phase.PREPARED or operation.revision != 0:
            raise ParentInitialCheckpointError("Exact PREPARED operation required")
        if bool(workbook.ReadOnly) or bool(workbook.Saved):
            raise ParentInitialCheckpointError("Writable staged workbook required")
        raw_snapshot, raw_root = Path(prepared_snapshot), Path(evidence_root)
        if raw_snapshot.is_symlink() or raw_root.is_symlink():
            raise ParentInitialCheckpointError("Symbolic link evidence refused")
        snapshot = raw_snapshot.resolve(strict=True)
        root = raw_root.resolve(strict=True)
        live = Path(str(workbook.FullName)).resolve(strict=True)
        if (not root.is_dir() or not snapshot.is_file() or not live.is_file()
                or snapshot.samefile(live)
                or live.suffix.casefold() != ".xlsm" or snapshot.suffix.casefold() != ".xlsm"
                or file_sha256(snapshot) != expected_snapshot_sha256):
            raise ParentInitialCheckpointError("Independent PREPARED snapshot and live file required")
        live_before = file_sha256(live)
        prior = _read_journal(snapshot)
        history = decode_operation_journal(prior)
        ws = workbook.Worksheets(JOURNAL_SHEET)
        if (not history or history[-1] != operation or not bool(ws.ProtectContents)
                or int(ws.Visible) != 2 or read_native_journal_rows(ws) != prior):
            raise ParentInitialCheckpointError("Staged workbook journal history differs")
        # The saved live workbook must still be the PREPARED version, not a
        # competing inner Save or another operation.
        if _read_journal(live) != prior or live_before != expected_snapshot_sha256:
            raise ParentInitialCheckpointError("Live file differs from durable PREPARED snapshot")
        folder = root / ("initial-checkpoint-" + uuid4().hex)
        folder.mkdir(exist_ok=False)
        checkpoint = folder / "initial-staged.xlsm"
        workbook.SaveCopyAs(str(checkpoint))
        if (not checkpoint.is_file() or file_sha256(live) != live_before
                or bool(workbook.Saved) or read_native_journal_rows(ws) != prior
                or file_sha256(snapshot) != expected_snapshot_sha256):
            raise ParentInitialCheckpointError("Parent checkpoint SaveCopyAs altered source evidence")
        result = verify_parent_initial_checkpoint(
            snapshot, checkpoint, operation=operation,
            expected_snapshot_sha256=expected_snapshot_sha256,
            baseline_date=baseline_date, approved_shared_memberships=approved_shared_memberships,
            **({"allow_empty_day": True} if allow_empty_day else {}),
            **({"allow_reconciliation_pending": True} if allow_reconciliation_pending else {}),
            source_excel_factory=source_excel_factory,
            input_ledger_excel_factory=input_ledger_excel_factory,
            master_excel_factory=master_excel_factory,
            therapist_excel_factory=therapist_excel_factory,
            journal_excel_factory=journal_excel_factory,
        )
        if (Path(str(workbook.FullName)).resolve(strict=True) != live
                or bool(workbook.Saved) or bool(workbook.ReadOnly)
                or file_sha256(live) != live_before or read_native_journal_rows(ws) != prior):
            raise ParentInitialCheckpointError("Live source changed during independent checkpoint verification")
        return result
    except ParentInitialCheckpointError:
        raise
    except Exception:
        raise ParentInitialCheckpointError("Parent initial checkpoint capture failed") from None
