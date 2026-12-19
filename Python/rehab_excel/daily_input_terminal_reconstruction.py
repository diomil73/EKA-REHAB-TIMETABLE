"""Construct an unpromoted terminal recovery from a verified FAILED candidate
and a separately saved native journal witness.

Excel Save may rewrite nonjournal resources. Never accept or promote that
witness as the recovered workbook. Carry only the independently verified
append-only journal history into the exact PREPARED package. A trusted receipt,
transaction ownership, and authorization remain separate requirements.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile

from .authoritative_commit import file_sha256
from .daily_input_full_rollback_audit import (
    _package_members, _read_journal, audit_full_workbook_rollback,
    audit_restored_business_state_before_rollback,
)
from .daily_input_journal import append_operation_journal, decode_operation_journal
from .daily_input_operation import (
    DailyInputOperationPhase as Phase, advance_daily_input_operation,
)
from .daily_input_rollback_candidate import _journal_xml_for_history
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly


class TerminalRecoveryError(RuntimeError):
    """Fail closed; preserve all inputs and any newly created evidence."""


@dataclass(frozen=True)
class VerifiedTerminalCandidate:
    output_path: Path
    snapshot_sha256: str
    failed_candidate_sha256: str
    native_witness_sha256: str
    output_sha256: str
    nonjournal_members_matched: int
    native_excel_version: str
    # Not a trusted receipt, operational rollback or promotion authorization.


def reconstruct_verified_terminal_candidate(
    prepared_snapshot: str | Path, failed_candidate: str | Path,
    native_witness: str | Path, output_path: str | Path, *,
    expected_snapshot_sha256: str, excel_factory=None, require_vba: bool = True,
) -> VerifiedTerminalCandidate:
    """Reconstruct only from snapshot bytes and independently verified journal.

    All inputs are read-only; the output must be new. No Excel Save, VBA,
    production promotion or acceptance is performed by this function.
    """
    try:
        if type(require_vba) is not bool:
            raise TerminalRecoveryError("Invalid VBA requirement")
        raw = tuple(Path(p) for p in (
            prepared_snapshot, failed_candidate, native_witness, output_path,
        ))
        if any(p.is_symlink() for p in raw):
            raise TerminalRecoveryError("Symlink paths refused")
        snapshot, candidate, witness, output = (
            p.resolve() for p in raw
        )
        inputs = (snapshot, candidate, witness)
        paths = (*inputs, output)
        if (len(set(paths)) != 4 or any(p.suffix.casefold() != ".xlsm" for p in paths)
                or not all(p.is_file() for p in inputs)
                or any(a.samefile(b) for i, a in enumerate(inputs) for b in inputs[i+1:])
                or output.exists() or not output.parent.is_dir()):
            raise TerminalRecoveryError("Distinct existing inputs and NEW output required")
        if not require_vba and (
            not output.parent.name.startswith("DIOMIL_SYNTHETIC_ROLLBACK_")
            or any(p.parent != output.parent or not p.name.startswith("fictional-")
                   for p in paths)
        ):
            raise TerminalRecoveryError("Macro-free mode requires isolated fictional evidence")
        digests = {p: file_sha256(p) for p in inputs}
        if digests[snapshot] != expected_snapshot_sha256:
            raise TerminalRecoveryError("Prepared snapshot receipt mismatch")
        preaudit = audit_restored_business_state_before_rollback(
            snapshot, candidate, expected_snapshot_sha256=expected_snapshot_sha256,
            require_vba=require_vba,
        )
        history = _read_journal(candidate)
        failed = decode_operation_journal(history)[-1]
        if failed.phase != Phase.FAILED:
            raise TerminalRecoveryError("Verified FAILED history required")
        rolled = advance_daily_input_operation(failed, Phase.ROLLED_BACK, rollback_verified=True)
        expected = append_operation_journal(history, rolled)
        if _read_journal(witness) != expected:
            raise TerminalRecoveryError("Native witness does not contain the exact terminal append")
        # Validate all native witness package relationships and require VBA when
        # requested, but never copy ANY nonjournal resource from the witness.
        _package_members(witness, require_vba=require_vba)
        candidate_version = verify_native_excel_readonly(
            candidate, history, excel_factory=excel_factory,
        )
        witness_version = verify_native_excel_readonly(
            witness, expected, excel_factory=excel_factory,
        )
        if (not isinstance(candidate_version, str) or not candidate_version.strip()
                or witness_version != candidate_version
                or any(file_sha256(p) != digest for p, digest in digests.items())):
            raise TerminalRecoveryError("Native witness or input evidence changed")
        parts, journal = _package_members(snapshot, require_vba=require_vba)
        journal_bytes = _journal_xml_for_history(parts[journal], expected)
        with ZipFile(snapshot, "r") as source, ZipFile(output, "x") as target:
            for info in source.infolist():
                target.writestr(info, journal_bytes if info.filename == journal else parts[info.filename])
        final = audit_full_workbook_rollback(
            snapshot, output, expected_snapshot_sha256=expected_snapshot_sha256,
            require_vba=require_vba,
        )
        if (_read_journal(output) != expected
                or preaudit.checked_nonjournal_parts != final.checked_nonjournal_parts):
            raise TerminalRecoveryError("Reconstructed terminal differs from verified history")
        final_version = verify_native_excel_readonly(
            output, expected, excel_factory=excel_factory,
        )
        if (final_version != candidate_version
                or file_sha256(output) != final.restored_sha256
                or any(file_sha256(p) != digest for p, digest in digests.items())):
            raise TerminalRecoveryError("Final native readback or input evidence changed")
        return VerifiedTerminalCandidate(
            output, digests[snapshot], digests[candidate], digests[witness],
            final.restored_sha256, final.checked_nonjournal_parts, final_version,
        )
    except TerminalRecoveryError:
        raise
    except Exception:
        raise TerminalRecoveryError("Terminal reconstruction or independent readback failed") from None
