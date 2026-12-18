"""Fictional-only NATIVE Excel terminal journal append on a NEW recovery copy.

This moves the synthetic terminal experiment beyond ZIP-only journal editing:
Excel itself writes the terminal journal record to a newly copied fictional
recovery candidate. The original PREPARED, FAILED and verified recovery
candidate stay untouched. Final strict nonjournal ZIP equality and native
read-only reopen are required, not assumed. Excel Save may legitimately
modify unrelated package bytes, in which case this diagnostic FAILS CLOSED.

No H10, production Apply/Restore, trusted attestation or permission to
record a real operational ROLLED_BACK can be derived from this experiment.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import shutil

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import (
    _read_journal, audit_full_workbook_rollback,
    audit_restored_business_state_before_rollback,
)
from .daily_input_journal import decode_operation_journal
from .daily_input_journal_sheet import (
    read_native_journal_rows, stage_native_operation_revision_with_prefix,
)
from .daily_input_operation import (
    DailyInputOperationPhase as Phase, advance_daily_input_operation,
)
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly


class FictionalNativeTerminalError(RuntimeError):
    """Terminal experiment failed; preserve every fictional file."""


@dataclass(frozen=True)
class FictionalNativeTerminalReadback:
    output_sha256: str
    nonjournal_members_matched: int
    native_excel_version: str
    # Deliberately no trusted phase report or operational success.


def append_fictional_terminal_in_excel(
    prepared_snapshot: str | Path,
    verified_candidate: str | Path,
    native_terminal: str | Path,
    *,
    expected_snapshot_sha256: str,
    excel_factory,
) -> FictionalNativeTerminalReadback:
    """Mutate ONLY a newly exclusive fictional copy, never the originals."""
    try:
        snapshot = Path(prepared_snapshot).resolve(strict=True)
        candidate = Path(verified_candidate).resolve(strict=True)
        if Path(native_terminal).is_symlink():
            raise FictionalNativeTerminalError("Symlink output refused")
        terminal = Path(native_terminal).resolve(strict=False)
    except (OSError, ValueError, TypeError):
        raise FictionalNativeTerminalError("Invalid fictional terminal paths") from None
    if (len({snapshot, candidate, terminal}) != 3
            or not snapshot.is_file() or not candidate.is_file()
            or terminal.exists() or not terminal.parent.is_dir()
            or terminal.parent != snapshot.parent
            or terminal.parent != candidate.parent
            or not terminal.parent.name.startswith("DIOMIL_SYNTHETIC_ROLLBACK_")
            or any(not item.name.startswith("fictional-")
                   or item.suffix.casefold() != ".xlsm"
                   for item in (snapshot, candidate, terminal))
            or type(expected_snapshot_sha256) is not str
            or len(expected_snapshot_sha256) != 64
            or any(c not in "0123456789abcdef"
                   for c in expected_snapshot_sha256)):
        raise FictionalNativeTerminalError("Only isolated fictional source files allowed")
    if excel_factory is None or not callable(excel_factory):
        raise FictionalNativeTerminalError("Explicit native Excel factory required")
    before_snapshot = file_sha256(snapshot)
    before_candidate = file_sha256(candidate)
    if before_snapshot != expected_snapshot_sha256:
        raise FictionalNativeTerminalError("Prepared snapshot digest changed")

    try:
        # A detached candidate has to be exact-recovered (apart from journal)
        # with last durable phase FAILED, before writing any terminal marker.
        audit_restored_business_state_before_rollback(
            snapshot, candidate, expected_snapshot_sha256=before_snapshot,
            require_vba=False,
        )
        history = _read_journal(candidate)
        decoded = decode_operation_journal(history)
        if not decoded or decoded[-1].phase != Phase.FAILED:
            raise FictionalNativeTerminalError("Durable FAILED journal required")
        rollback = advance_daily_input_operation(
            decoded[-1], Phase.ROLLED_BACK, rollback_verified=True,
        )
        with candidate.open("rb") as source, terminal.open("xb") as target:
            shutil.copyfileobj(source, target)
            target.flush()
        app = None
        workbook = None
        cleanup_failed = False
        try:
            app = excel_factory()
            app.AutomationSecurity = 3
            app.Visible = False
            app.DisplayAlerts = False
            app.EnableEvents = False
            app.AskToUpdateLinks = False
            workbook = app.Workbooks.Open(
                str(terminal), UpdateLinks=0, ReadOnly=False,
                AddToMru=False, IgnoreReadOnlyRecommended=True,
            )
            if bool(workbook.ReadOnly):
                raise FictionalNativeTerminalError("Terminal workbook opened read-only")
            if read_native_journal_rows(
                workbook.Worksheets("DAILY_INPUT_JOURNAL")
            ) != history:
                raise FictionalNativeTerminalError("Candidate journal changed on open")
            if not stage_native_operation_revision_with_prefix(
                workbook, rollback, expected_prior_rows=history,
            ):
                raise FictionalNativeTerminalError("Terminal append not staged")
            workbook.Save()
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    cleanup_failed = True
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    cleanup_failed = True
        if cleanup_failed:
            raise FictionalNativeTerminalError("Excel cleanup after terminal failed")
        target_history = _read_journal(terminal)
        if decode_operation_journal(target_history)[-1] != rollback:
            raise FictionalNativeTerminalError("Terminal journal history mismatched")
        native_version = verify_native_excel_readonly(
            terminal, target_history, excel_factory=excel_factory,
        )
        audit = audit_full_workbook_rollback(
            snapshot, terminal, expected_snapshot_sha256=before_snapshot,
            require_vba=False,
        )
        if (type(native_version) is not str or not native_version.strip()
                or audit.restored_sha256 != file_sha256(terminal)
                or file_sha256(snapshot) != before_snapshot
                or file_sha256(candidate) != before_candidate):
            raise FictionalNativeTerminalError("Terminal native or package evidence changed")
        return FictionalNativeTerminalReadback(
            output_sha256=audit.restored_sha256,
            nonjournal_members_matched=audit.checked_nonjournal_parts,
            native_excel_version=native_version,
        )
    except FictionalNativeTerminalError:
        raise
    except Exception:
        raise FictionalNativeTerminalError(
            "Fictional terminal Excel write or independent audit failed"
        ) from None
