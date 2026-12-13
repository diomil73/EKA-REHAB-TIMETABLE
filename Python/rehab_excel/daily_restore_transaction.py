"""Pure transaction protocol for the five-sheet Restore commit.

This module is an executable model only. It is not wired to Excel COM/VBA and
cannot authorize production writes. The adapters used by tests model exact owned
state and independently verified rollback, including injected partial failures.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Mapping, Protocol


RESTORE_SHEET_ORDER = (
    "DAILY_REPLACEMENT_FACTS",
    "DAILY_CHANGE_LEDGER",
    "THERAPIST_DAILY",
    "MASTER_SCHEDULE",
    "DAILY_STATISTICS",
)


class RestoreTransactionError(RuntimeError):
    pass


class RestoreSheetAdapter(Protocol):
    sheet_name: str

    def preflight(self) -> None: ...
    def snapshot_owned_state(self) -> object: ...
    def commit_owned_state(self) -> None: ...
    def verify_committed_state(self) -> None: ...
    def restore_snapshot(self, snapshot: object) -> None: ...
    def verify_restored_snapshot(self, snapshot: object) -> None: ...


@dataclass(frozen=True)
class RestoreTransactionReceipt:
    committed_sheets: tuple[str, ...]
    rollback_verified: bool
    failed_sheet: str | None
    snapshot_cleanup_errors: tuple[str, ...] = ()


def _release_snapshots(
    adapters: Mapping[str, RestoreSheetAdapter],
    snapshots: Mapping[str, object],
    order: tuple[str, ...],
) -> tuple[str, ...]:
    errors: list[str] = []
    for name in reversed(order):
        release = getattr(adapters[name], "release_snapshot", None)
        if not callable(release):
            continue
        try:
            release(snapshots[name])
        except Exception as exc:
            errors.append(f"{name}: snapshot release failed: {exc}")
    return tuple(errors)


def execute_restore_transaction(
    adapters: Mapping[str, RestoreSheetAdapter],
    *,
    save_workbook: Callable[[], None] | None = None,
) -> RestoreTransactionReceipt:
    """Preflight/snapshot all sheets, commit in fixed order, verify, or rollback.

    All preflight and snapshots complete before the first write. Any commit or
    post-commit verification failure triggers reverse-order restoration of every
    captured sheet, including the sheet whose commit may have partially failed.
    A rollback is not accepted unless every restored snapshot verifies.
    """
    if tuple(adapters.keys()) != RESTORE_SHEET_ORDER:
        raise RestoreTransactionError("Restore adapters must match the exact five-sheet order")

    # Phase 1: complete preflight. No mutation is permitted in this phase.
    for name in RESTORE_SHEET_ORDER:
        adapter = adapters[name]
        if adapter.sheet_name != name:
            raise RestoreTransactionError(f"Adapter identity mismatch for {name}")
        adapter.preflight()

    # Phase 2: capture every target before the first commit.
    snapshots: dict[str, object] = {}
    try:
        for name in RESTORE_SHEET_ORDER:
            snapshots[name] = adapters[name].snapshot_owned_state()
    except Exception:
        _release_snapshots(adapters, snapshots, RESTORE_SHEET_ORDER)
        raise

    committed: list[str] = []
    failed_sheet: str | None = None
    try:
        # Phase 3: commit only adapter-defined owned state.
        for name in RESTORE_SHEET_ORDER:
            failed_sheet = name
            adapters[name].commit_owned_state()
            committed.append(name)

        # Persist the five-sheet commit before accepting post-write verification.
        if save_workbook is not None:
            failed_sheet = "WORKBOOK_SAVE"
            save_workbook()

        # Phase 4: verify all five projections after all writes.
        for name in RESTORE_SHEET_ORDER:
            failed_sheet = name
            adapters[name].verify_committed_state()

        cleanup_errors = _release_snapshots(adapters, snapshots, RESTORE_SHEET_ORDER)
        return RestoreTransactionReceipt(
            tuple(committed),
            False,
            None,
            cleanup_errors,
        )
    except Exception as commit_error:
        rollback_errors: list[str] = []
        # Include every snapshot, not only completed commits: the failing
        # adapter may have performed a partial write before raising.
        for name in reversed(RESTORE_SHEET_ORDER):
            try:
                adapters[name].restore_snapshot(snapshots[name])
            except Exception as exc:  # continue attempting the remaining sheets
                rollback_errors.append(f"{name}: restore failed: {exc}")

        # Some projections are derived from another sheet (for example the
        # THERAPIST_DAILY ledger panel is rendered from DAILY_CHANGE_LEDGER).
        # Rebuild these only after every sheet's owned cells have been restored.
        for name in RESTORE_SHEET_ORDER:
            finalize = getattr(adapters[name], "finalize_rollback", None)
            if not callable(finalize):
                continue
            try:
                finalize(snapshots[name])
            except Exception as exc:
                rollback_errors.append(f"{name}: rollback finalization failed: {exc}")

        if save_workbook is not None:
            try:
                save_workbook()
            except Exception as exc:
                rollback_errors.append(f"WORKBOOK_SAVE: rollback save failed: {exc}")

        for name in RESTORE_SHEET_ORDER:
            try:
                adapters[name].verify_restored_snapshot(snapshots[name])
            except Exception as exc:
                rollback_errors.append(f"{name}: verification failed: {exc}")

        cleanup_errors = _release_snapshots(adapters, snapshots, RESTORE_SHEET_ORDER)
        rollback_errors.extend(cleanup_errors)
        if rollback_errors:
            raise RestoreTransactionError(
                f"Commit failed at {failed_sheet}; rollback UNVERIFIED or cleanup failed: "
                + "; ".join(rollback_errors)
            ) from commit_error
        raise RestoreTransactionError(
            f"Commit failed at {failed_sheet}; rollback verified"
        ) from commit_error
