"""Disposable fictional journal persistence in native Excel. NOT operational acceptance.

No patient source, existing workbook, VBA, Apply or Restore is opened/executed.
No success, COMPLETE or ROLLED_BACK operational claims are made.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from rehab_excel.daily_input_journal_sheet import (  # noqa: E402
    ensure_daily_input_journal_sheet, read_native_journal_rows,
    stage_native_operation_revision_with_prefix,
    verify_reopened_native_journal_revision,
)
from rehab_excel.daily_input_operation import (  # noqa: E402
    DailyInputOperation, DailyInputOperationPhase as Phase,
    advance_daily_input_operation,
)


class SyntheticNativeJournalError(RuntimeError):
    pass


def _fresh_excel():
    if sys.platform != "win32":
        raise SyntheticNativeJournalError("Native Excel requires Windows")
    try:
        import win32com.client
    except ImportError:
        raise SyntheticNativeJournalError("Native Excel COM unavailable") from None
    return win32com.client.DispatchEx("Excel.Application")


def _configure(excel):
    excel.AutomationSecurity = 3  # Force-disable macros.
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.EnableEvents = False
    excel.AskToUpdateLinks = False


def _digest(path):
    if not path.is_file():
        raise SyntheticNativeJournalError("Synthetic output missing")
    return sha256(path.read_bytes()).hexdigest()


def _verify_independently(path, expected, operation, factory):
    excel, book = None, None
    try:
        excel = factory()
        _configure(excel)
        initial = _digest(path)
        book = excel.Workbooks.Open(
            str(path), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        history = verify_reopened_native_journal_revision(
            book, expected_rows=expected, expected_operation=operation,
        )
        if history[-1] != operation:
            raise SyntheticNativeJournalError("Reopened revision differs")
        book.Close(SaveChanges=False)
        book = None
        if _digest(path) != initial:
            raise SyntheticNativeJournalError("Read-only verification modified workbook")
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if excel is not None:
                excel.Quit()


def run_disposable_native_journal_check(
    output_path, *, excel_factory=None, pending_decision=False, fictional_failure=False,
):
    """Test journal persistence only, never actual phase/business verification."""
    path = Path(output_path).resolve()
    if path.suffix.casefold() != ".xlsx" or path.exists():
        raise SyntheticNativeJournalError("Unused .xlsx output path required")
    if not path.parent.is_dir():
        raise SyntheticNativeJournalError("Output directory must already exist")
    factory = excel_factory or _fresh_excel
    writer, book = None, None
    phases = []
    try:
        writer = factory()
        _configure(writer)
        book = writer.Workbooks.Add()
        ensure_daily_input_journal_sheet(book, save_after_create=False)
        book.SaveAs(str(path), FileFormat=51)
        operation = DailyInputOperation(
            operation_id="FICTIONAL-JOURNAL-PERSISTENCE-ONLY",
            source_sha256=_digest(path), service_date="2026-12-17",
        )
        committed = advance_daily_input_operation(
            operation, Phase.INPUT_AND_LEDGER_COMMITTED,
        )
        projected = advance_daily_input_operation(
            committed, Phase.PROJECTIONS_VERIFIED,
        )
        if type(pending_decision) is not bool or type(fictional_failure) is not bool:
            raise SyntheticNativeJournalError("Diagnostic mode must be Boolean")
        if pending_decision and fictional_failure:
            raise SyntheticNativeJournalError("Failure and pending modes cannot overlap")
        if fictional_failure:
            failed = advance_daily_input_operation(
                committed, Phase.FAILED, failure_code="FICTIONAL_INJECTED_FAILURE",
            )
            # No ROLLED_BACK marker without a separate, verified whole-workbook
            # recovery. This test proves persistent FAILED history only.
            steps = (operation, committed, failed)
        elif pending_decision:
            pending = advance_daily_input_operation(
                projected, Phase.PENDING_OPERATOR_DECISION,
            )
            replacements = advance_daily_input_operation(
                pending, Phase.REPLACEMENTS_RESOLVED,
                operator_resolution="manual_completed",
            )
            steps = (operation, committed, projected, pending, replacements)
        else:
            replacements = advance_daily_input_operation(
                projected, Phase.REPLACEMENTS_RESOLVED,
            )
            steps = (operation, committed, projected, replacements)
        expected = ()
        for index, step in enumerate(steps):
            if not stage_native_operation_revision_with_prefix(
                book, step, expected_prior_rows=expected,
            ):
                raise SyntheticNativeJournalError("Unexpected idempotent append")
            expected = read_native_journal_rows(book.Worksheets("DAILY_INPUT_JOURNAL"))
            book.Save()
            book.Close(SaveChanges=False)
            book = None
            writer.Quit()
            writer = None
            _verify_independently(path, expected, step, factory)
            phases.append(step.phase.value)
            if index < len(steps) - 1:
                writer = factory()
                _configure(writer)
                book = writer.Workbooks.Open(
                    str(path), UpdateLinks=0, ReadOnly=False,
                    AddToMru=False, IgnoreReadOnlyRecommended=True,
                )
                if bool(book.ReadOnly):
                    raise SyntheticNativeJournalError("Writer opened read-only")
                if read_native_journal_rows(book.Worksheets("DAILY_INPUT_JOURNAL")) != expected:
                    raise SyntheticNativeJournalError("Journal prefix changed")
        return tuple(phases)
    except Exception:
        # Keep any created file for forensics; do not claim rollback.
        raise SyntheticNativeJournalError("Synthetic native persistence failed") from None
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if writer is not None:
                writer.Quit()


def main(argv=None):
    parser = argparse.ArgumentParser(description="Disposable native journal persistence test")
    parser.add_argument("--output", type=Path, required=True)
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--pending-decision", action="store_true")
    modes.add_argument("--fictional-failure", action="store_true")
    args = parser.parse_args(argv)
    try:
        phases = run_disposable_native_journal_check(
            args.output, pending_decision=args.pending_decision,
            fictional_failure=args.fictional_failure,
        )
    except Exception:
        print("SAFETY STOP: SYNTHETIC JOURNAL NATIVE PERSISTENCE FAILED")
        print("PRESERVE_CREATED_OUTPUT=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("SYNTHETIC_JOURNAL_REVISIONS_READBACK=" + ",".join(phases))
    print("SYNTHETIC_JOURNAL_NATIVE_PERSISTENCE=GREEN")
    print("OPERATION_LEVEL_ROLLBACK=NOT_TESTED")
    print("REAL_BUSINESS_PHASE_EVIDENCE=NOT_TESTED")
    print("PRODUCTION_APPLY_INVOKED=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
