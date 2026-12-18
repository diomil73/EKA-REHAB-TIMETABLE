"""Read-only, fail-closed ownership gate for the actual H10 Daily Apply VBA.

This is not a transaction executor. It gives the later single-owner coordinator
an exact, testable migration boundary: every reachable nested writer must give
up its own durable Save/SaveCopyAs and compensating Restore before the outer
operation may own the one consistent workbook transaction.

The guard NEVER enables Apply, repairs VBA automatically or treats source
analysis as proof of business-state recovery.
"""
from __future__ import annotations

from dataclasses import dataclass
import re


class SingleOwnerContractError(RuntimeError):
    """Unsatisfied single-owner source contract; no Apply authorization."""


@dataclass(frozen=True)
class InnerWriterOwnership:
    module: str
    procedure: str
    durable_save_lines: tuple[int, ...]
    backup_lines: tuple[int, ...]
    recovery_lines: tuple[int, ...]

    @property
    def has_competing_owner(self) -> bool:
        return bool(
            self.durable_save_lines or self.backup_lines or self.recovery_lines
        )


# Exact active source set, including the reentrant patch writer called from
# replacement persistence. Never infer all VBA procedures are transaction-safe.
WRITERS = (
    ("modDailyInputAction", "ApplyValidatedDailyInputPayload"),
    ("modGlobalReplacementAction", "PersistReplacementPayload"),
    ("modGlobalReplacementAction", "ResolveDailyReplacementsInPlace"),
)


def _procedure_lines(source: str, name: str) -> tuple[tuple[int, str], ...]:
    if type(source) is not str or type(name) is not str or not name:
        raise SingleOwnerContractError("VBA source or procedure unavailable")
    lines = source.splitlines()
    start = [
        index for index, value in enumerate(lines)
        if re.match(
            rf"^\s*(?:Public|Private)\s+(?:Sub|Function)\s+{re.escape(name)}\b",
            value, re.IGNORECASE,
        )
    ]
    if len(start) != 1:
        raise SingleOwnerContractError("Expected exactly one named VBA writer")
    first = start[0]
    end = next((
        i for i in range(first + 1, len(lines))
        if re.match(r"^\s*End\s+(?:Function|Sub)\s*$", lines[i], re.IGNORECASE)
    ), None)
    if end is None:
        raise SingleOwnerContractError("Unterminated named VBA writer")
    return tuple((i + 1, lines[i]) for i in range(first, end + 1))


def inspect_single_owner_sources(
    action_source: str, replacement_source: str,
) -> tuple[InnerWriterOwnership, ...]:
    """Inventory reachable inner durability, not comments or message literals."""
    modules = {
        "modDailyInputAction": action_source,
        "modGlobalReplacementAction": replacement_source,
    }
    result = []
    for module, procedure in WRITERS:
        body = _procedure_lines(modules[module], procedure)
        saves = []
        backups = []
        recovery = []
        for number, line in body:
            clean = line.split("'", 1)[0].strip()
            if not clean or clean.startswith('"'):
                continue
            # Treat source tokens conservatively. Fail closed even if a future
            # syntax change produces an unfamiliar ownership mechanism.
            if re.search(r"\b(?:ThisWorkbook|ActiveWorkbook)\.Save\b(?!CopyAs)", clean, re.I):
                saves.append(number)
            if re.search(r"\b(?:SaveCopyAs|SaveAs)\b", clean, re.I):
                backups.append(number)
            if re.search(
                r"\b(?:RestorePatchesFromRollback|RestoreDailyChangeLedgerFromRollback|"
                r"RestoreReplacementTransaction|PersistRollback|RollbackAttempt|"
                r"RecoveryAttempt)\b", clean, re.I,
            ):
                recovery.append(number)
        result.append(InnerWriterOwnership(
            module, procedure, tuple(saves), tuple(backups), tuple(recovery),
        ))
    return tuple(result)


def require_single_owner_sources(
    action_source: str, replacement_source: str,
) -> tuple[InnerWriterOwnership, ...]:
    """Reject the current legacy nested writes until ownership is refactored.

    Pure source check ONLY. Successful return will never authorize Apply and
    cannot substitute phase-evidence attestation, native readback or rollback.
    """
    inspected = inspect_single_owner_sources(action_source, replacement_source)
    if any(writer.has_competing_owner for writer in inspected):
        raise SingleOwnerContractError(
            "Nested durable save, backup or recovery owner remains in VBA"
        )
    return inspected
