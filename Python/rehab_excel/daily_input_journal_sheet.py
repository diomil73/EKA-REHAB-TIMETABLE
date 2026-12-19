"""Native Excel worksheet contract for DAILY_INPUT_JOURNAL.

Only provisions or inspects the protected, veryHidden journal sheet. It never
clears an existing journal and does not append operational state. Appending
requires a later transaction-aware writer with retained rollback evidence.
"""
from __future__ import annotations

from .daily_input_journal import (
    JOURNAL_HEADERS,
    JOURNAL_SHEET,
    DailyInputJournalError,
    decode_operation_journal,
    append_operation_journal,
    verify_operation_journal_readback,
)
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from .daily_input_phase_evidence import (
    EvidenceKind, PhaseEvidenceContractError, required_evidence_for_transition,
)
from .daily_input_phase_verifier_contract import (
    DailyInputPhaseVerifierReport, PhaseVerifierContractError,
    validate_phase_verifier_report,
)
from .daily_input_verifier_attestation import (
    UntrustedVerifierAttestationClaim, VerifierAttestationError,
    require_trusted_verifier_attestation,
)


class DailyInputJournalSheetError(RuntimeError):
    pass


def _cell_value(ws, row: int, column: int):
    cell = ws.Cells(row, column)
    if getattr(cell, "HasFormula", False):
        raise DailyInputJournalSheetError("Formula in DAILY_INPUT_JOURNAL")
    value = cell.Value2
    if getattr(cell, "Text", "") == "#VALUE!":
        raise DailyInputJournalSheetError("Excel error in DAILY_INPUT_JOURNAL")
    return value


def read_native_journal_rows(ws) -> tuple[tuple, ...]:
    if str(ws.Name) != JOURNAL_SHEET:
        raise DailyInputJournalSheetError("Unexpected DAILY_INPUT journal worksheet")
    headers = tuple(_cell_value(ws, 1, col) for col in range(1, 6))
    if headers != JOURNAL_HEADERS:
        raise DailyInputJournalSheetError("Invalid DAILY_INPUT journal worksheet headers")
    last_row = max(int(ws.Cells(ws.Rows.Count, col).End(-4162).Row) for col in range(1, 6))  # xlUp
    rows = []
    for row in range(2, last_row + 1):
        values = tuple(_cell_value(ws, row, col) for col in range(1, 6))
        if not any(value is not None for value in values):
            raise DailyInputJournalSheetError("Blank row inside append-only journal")
        if any(value is None for value in values):
            raise DailyInputJournalSheetError("Partial row inside append-only journal")
        if type(values[1]) is not int:
            # Excel COM may expose integral numeric cells as float.
            if type(values[1]) is float and values[1].is_integer():
                values = (values[0], int(values[1]), *values[2:])
            else:
                raise DailyInputJournalSheetError("Invalid journal revision cell type")
        rows.append(values)
    try:
        decode_operation_journal(rows)
    except DailyInputJournalError as exc:
        raise DailyInputJournalSheetError("Native journal history failed integrity validation") from exc
    return tuple(rows)


def ensure_daily_input_journal_sheet(workbook, *, save_after_create: bool = True):
    """Create a protected/veryHidden sheet; caller may own the final Save.

    Default remains immediate Save for existing callers. The native journal
    provisioner defers Save until after structural validation, ensuring one
    intentional Excel Save boundary for its new-sheet-only staging path.
    """
    # Enumerate explicitly instead of treating every COM lookup error as
    # "sheet missing". A disconnected/invalid Excel session must fail closed.
    ws = None
    for index in range(1, int(workbook.Worksheets.Count) + 1):
        candidate = workbook.Worksheets(index)
        if str(candidate.Name) == JOURNAL_SHEET:
            ws = candidate
            break
    exists = ws is not None

    if not exists:
        ws = workbook.Worksheets.Add(After=workbook.Worksheets(workbook.Worksheets.Count))
        ws.Name = JOURNAL_SHEET
        for column, header in enumerate(JOURNAL_HEADERS, start=1):
            ws.Cells(1, column).Value2 = header
        ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
        ws.EnableSelection = -4142  # xlNoSelection
        ws.Visible = 2  # xlSheetVeryHidden

    # A newly provisioned journal is not durable until every structural
    # invariant and the empty-history readback have been checked.
    if str(ws.Name) != JOURNAL_SHEET:
        raise DailyInputJournalSheetError("Journal worksheet name mismatch")
    if int(ws.Visible) != 2:
        raise DailyInputJournalSheetError("DAILY_INPUT_JOURNAL must be veryHidden")
    if not bool(ws.ProtectContents):
        raise DailyInputJournalSheetError("DAILY_INPUT_JOURNAL must be protected")

    rows = read_native_journal_rows(ws)
    if not exists:
        if rows:
            raise DailyInputJournalSheetError("New DAILY_INPUT_JOURNAL must start empty")
        if tuple(_cell_value(ws, 1, col) for col in range(1, 6)) != JOURNAL_HEADERS:
            raise DailyInputJournalSheetError("New journal header readback mismatch")
        if save_after_create:
            workbook.Save()
    return ws




def verify_reopened_native_journal_revision(
    reopened_workbook, *, expected_rows, expected_operation: DailyInputOperation
) -> tuple[DailyInputOperation, ...]:
    """Compare a caller-supplied read-only reopened workbook with expected history.

    An independent native Excel read-only reopen is a PRECONDITION established
    by the caller, not something this function can attest. This function only
    checks the exact row history, sheet protection and last operation identity.
    It cannot authorize Apply, COMPLETE, ROLLED_BACK or an attestation.
    """
    if type(expected_operation) is not DailyInputOperation:
        raise DailyInputJournalSheetError("Invalid expected operation")
    try:
        frozen_expected = tuple(tuple(row) for row in expected_rows)
        decode_operation_journal(frozen_expected)
    except (TypeError, ValueError, DailyInputJournalError):
        raise DailyInputJournalSheetError("Invalid expected journal history") from None
    if not frozen_expected:
        raise DailyInputJournalSheetError("Expected journal history is empty")
    try:
        if not bool(reopened_workbook.ReadOnly):
            raise DailyInputJournalSheetError("Journal readback requires read-only workbook")
        ws = reopened_workbook.Worksheets(JOURNAL_SHEET)
        if str(ws.Name) != JOURNAL_SHEET or int(ws.Visible) != 2 or not bool(ws.ProtectContents):
            raise DailyInputJournalSheetError("Reopened journal protection mismatch")
        actual_rows = read_native_journal_rows(ws)
        history = verify_operation_journal_readback(actual_rows, frozen_expected)
    except DailyInputJournalSheetError:
        raise
    except (DailyInputJournalError, Exception):
        raise DailyInputJournalSheetError("Reopened journal readback failed") from None
    if history[-1] != expected_operation:
        raise DailyInputJournalSheetError("Reopened journal operation mismatch")
    return history



def require_phase_authorization(
    operation: DailyInputOperation, *, expected_prior_rows,
    reports: tuple[DailyInputPhaseVerifierReport, ...],
    claims: tuple[UntrustedVerifierAttestationClaim, ...],
) -> tuple[tuple, ...]:
    """Validate proofs before the parent captures or changes any journal state.

    The legacy low-level staging primitive has no authority to claim a
    verified phase. This entry point requires each independent proof obligation
    to be individually validated and authenticated before it calls that
    primitive. No trusted external attestation root is installed today, so a
    positive phase must fail without modifying workbook state.
    """
    if type(operation) is not DailyInputOperation:
        raise DailyInputJournalSheetError("Invalid candidate operation")
    if type(reports) is not tuple or type(claims) is not tuple:
        raise DailyInputJournalSheetError("Evidence and claims must be exact tuples")
    try:
        frozen_prior = tuple(tuple(row) for row in expected_prior_rows)
        previous = decode_operation_journal(frozen_prior)
        # Exact replay is intentionally blocked at this authorization boundary;
        # idempotent readback is offered by the lower-level staging primitive.
        if previous and previous[-1] == operation:
            raise DailyInputJournalSheetError("Existing phase cannot be reauthorized")
        # Reuse the canonical append validator for new operations, including
        # a new service date after a distinct terminal operation. Do not treat
        # its PREPARED revision as a continuation of yesterday's operation.
        append_operation_journal(frozen_prior, operation)
        if operation.phase == DailyInputOperationPhase.PREPARED:
            if operation.revision != 0:
                raise DailyInputJournalSheetError("New operation must begin at revision zero")
            required = (EvidenceKind.PREPARED_SNAPSHOT,)
            prior = None
        else:
            if not previous:
                raise DailyInputJournalSheetError("First revision must be PREPARED")
            prior = previous[-1]
            required = required_evidence_for_transition(prior, operation)
        if len(reports) != len(required) or len(claims) != len(required):
            raise DailyInputJournalSheetError("Missing or duplicate phase proof")
        if set(item.evidence_kind for item in reports) != {kind.value for kind in required}:
            raise DailyInputJournalSheetError("Phase proof kinds do not match obligation")
        if len(set(item.report_id for item in reports)) != len(reports):
            raise DailyInputJournalSheetError("Duplicate phase report identity")
        for kind in required:
            index = next(i for i, item in enumerate(reports) if item.evidence_kind == kind.value)
            report, claim = reports[index], claims[index]
            # Checks binding to operation, source, phase/revision and contract.
            validate_phase_verifier_report(report, operation, previous_operation=prior)
            # Even an internally consistent report is untrusted until independent
            # cryptographic attestation is available.
            require_trusted_verifier_attestation(report, claim)
    except DailyInputJournalSheetError:
        raise
    except (TypeError, ValueError, AttributeError, PhaseEvidenceContractError,
            PhaseVerifierContractError, VerifierAttestationError):
        raise DailyInputJournalSheetError("Phase evidence authorization unavailable or invalid") from None
    return frozen_prior


def stage_evidence_bound_native_operation_revision(
    workbook, operation: DailyInputOperation, *, expected_prior_rows,
    reports: tuple[DailyInputPhaseVerifierReport, ...],
    claims: tuple[UntrustedVerifierAttestationClaim, ...],
) -> bool:
    """Authorize through the pinned evidence gate, then stage the exact prefix."""
    frozen_prior = require_phase_authorization(
        operation, expected_prior_rows=expected_prior_rows,
        reports=reports, claims=claims,
    )
    return stage_native_operation_revision_with_prefix(
        workbook, operation, expected_prior_rows=frozen_prior,
    )


def stage_native_operation_revision_with_prefix(
    workbook, operation: DailyInputOperation, *, expected_prior_rows
) -> bool:
    """Stage a revision only against the caller's exact previously read prefix.

    This is a source-side compare-before-stage guard for the later transaction
    orchestrator. It does NOT Save, authorize a phase, attest a verifier,
    independently reopen a workbook, or unlock production Apply. The caller
    owns durable readback and operation-level recovery.
    """
    if type(operation) is not DailyInputOperation:
        raise DailyInputJournalSheetError("Invalid candidate operation")
    try:
        frozen_prior = tuple(tuple(row) for row in expected_prior_rows)
        decode_operation_journal(frozen_prior)
    except (TypeError, ValueError, DailyInputJournalError) as exc:
        raise DailyInputJournalSheetError("Invalid expected journal prefix") from None

    try:
        if bool(workbook.ReadOnly):
            raise DailyInputJournalSheetError("Journal staging requires writable workbook")
        ws = workbook.Worksheets(JOURNAL_SHEET)
    except DailyInputJournalSheetError:
        raise
    except Exception:
        raise DailyInputJournalSheetError("Existing journal sheet unavailable") from None

    if (str(ws.Name) != JOURNAL_SHEET or int(ws.Visible) != 2
            or not bool(ws.ProtectContents)):
        raise DailyInputJournalSheetError("Existing journal must be protected and veryHidden")

    actual_prior = read_native_journal_rows(ws)
    if actual_prior != frozen_prior:
        raise DailyInputJournalSheetError("Stale journal prefix: no revision staged")
    # Existing adapter owns write, protection recovery and in-memory readback.
    return append_native_operation_revision(workbook, operation)


def append_native_operation_revision(workbook, operation: DailyInputOperation) -> bool:
    """Stage ONE validated revision in a pre-existing journal, without saving.

    Intended only inside a larger, rollback-aware Apply/Restore transaction.
    Returns True for a newly staged revision; False for an exact idempotent
    retry. Never creates a journal, opens a workbook, saves, runs VBA, or
    reports clinical success. The caller must independently verify durability
    across Save/Close/Reopen and restore operational state on any failure.
    """
    try:
        if bool(workbook.ReadOnly):
            raise DailyInputJournalSheetError("Journal append requires writable disposable workbook")
        ws = workbook.Worksheets(JOURNAL_SHEET)
    except DailyInputJournalSheetError:
        raise
    except Exception:
        raise DailyInputJournalSheetError("Existing journal sheet unavailable") from None

    if (str(ws.Name) != JOURNAL_SHEET or int(ws.Visible) != 2
            or not bool(ws.ProtectContents)):
        raise DailyInputJournalSheetError("Existing journal must be protected and veryHidden")

    before = read_native_journal_rows(ws)
    try:
        expected = append_operation_journal(before, operation)
    except DailyInputJournalError:
        raise DailyInputJournalSheetError("Journal operation transition rejected") from None
    if expected == before:
        return False  # No mutation or protection toggling on exact retry.

    row_index = len(before) + 2
    if row_index > int(ws.Rows.Count):
        raise DailyInputJournalSheetError("Journal worksheet row limit reached")
    if any(_cell_value(ws, row_index, col) is not None for col in range(1, 6)):
        raise DailyInputJournalSheetError("Journal append target is not empty")

    touched = False
    try:
        ws.Unprotect()
        if bool(ws.ProtectContents):
            raise DailyInputJournalSheetError("Journal could not be unprotected")
        for column, value in enumerate(expected[-1], start=1):
            # Mark touched before writing, since a setter may partially succeed.
            touched = True
            ws.Cells(row_index, column).Value2 = value
        ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
        if not bool(ws.ProtectContents):
            raise DailyInputJournalSheetError("Journal could not be reprotected")
        if read_native_journal_rows(ws) != expected:
            raise DailyInputJournalSheetError("Journal staged revision readback mismatch")
        return True
    except Exception:
        # A failed attempt must not leave a partial revision as usable history.
        # Only the new target row may be cleared; prior revisions are immutable.
        rollback_verified = False
        try:
            if touched:
                if bool(ws.ProtectContents):
                    ws.Unprotect()
                if bool(ws.ProtectContents):
                    raise DailyInputJournalSheetError("Journal rollback cannot unlock sheet")
                for column in range(1, 6):
                    ws.Cells(row_index, column).ClearContents()
            if not bool(ws.ProtectContents):
                ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
            rollback_verified = (
                bool(ws.ProtectContents)
                and int(ws.Visible) == 2
                and read_native_journal_rows(ws) == before
            )
        except Exception:
            rollback_verified = False
        if rollback_verified:
            raise DailyInputJournalSheetError(
                "Journal staging failed; previous history restored and verified"
            ) from None
        raise DailyInputJournalSheetError(
            "Journal staging failed; rollback or protection unverified"
        ) from None
