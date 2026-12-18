"""Self-contained fictional full-workbook recovery candidate/native diagnostic.

Creates a fresh macro-free Excel .xlsm in a NEW synthetic folder; never opens
a patient workbook or invokes VBA. Recovery reconstructs every nonjournal
package member from a saved PREPARED snapshot, then only its journal chain.
ROLLED_BACK is a synthetic ZIP terminal fixture, NOT operational VBA recovery.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import shutil
import sys
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from rehab_excel.authoritative_commit import file_sha256  # noqa: E402
from rehab_excel.daily_input_full_rollback_audit import (  # noqa: E402
    _package_members, _read_journal, audit_full_workbook_rollback,
    audit_restored_business_state_before_rollback,
)
from rehab_excel.daily_input_journal import append_operation_journal  # noqa: E402
from rehab_excel.daily_input_journal_sheet import (  # noqa: E402
    ensure_daily_input_journal_sheet, read_native_journal_rows,
    stage_native_operation_revision_with_prefix,
)
from rehab_excel.daily_input_operation import (  # noqa: E402
    DailyInputOperation, DailyInputOperationPhase as Phase,
    advance_daily_input_operation,
)
from rehab_excel.daily_input_rollback_candidate import (  # noqa: E402
    _journal_xml_for_history,
)
from rehab_excel.daily_input_recovery_coordinator import (  # noqa: E402
    prepare_verified_recovery_candidate,
)
from rehab_excel.daily_input_fictional_native_terminal import (  # noqa: E402
    append_fictional_terminal_in_excel,
)
from tools.verify_daily_input_journal_prepared import (  # noqa: E402
    verify_native_excel_readonly,
)


class DisposableRecoveryError(RuntimeError):
    """Sanitized rejection of fictional-only recovery evidence."""


def _excel():
    if sys.platform != "win32":
        raise DisposableRecoveryError("Native Excel requires Windows")
    try:
        import win32com.client
    except ImportError:
        raise DisposableRecoveryError("Native Excel COM unavailable") from None
    return win32com.client.DispatchEx("Excel.Application")


def _configure(app):
    app.AutomationSecurity = 3
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AskToUpdateLinks = False


def _copy_exclusive(source, target):
    with source.open("rb") as reader, target.open("xb") as writer:
        shutil.copyfileobj(reader, writer)
        writer.flush()


def _open_mutable(path, factory):
    app = factory()
    book = None
    try:
        _configure(app)
        book = app.Workbooks.Open(
            str(path), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if bool(book.ReadOnly):
            raise DisposableRecoveryError("Fictional workbook opened read-only")
        return app, book
    except Exception:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            app.Quit()
        raise


def _close(app, book):
    error = False
    if book is not None:
        try:
            book.Close(SaveChanges=False)
        except Exception:
            error = True
    try:
        app.Quit()
    except Exception:
        error = True
    if error:
        raise DisposableRecoveryError("Native writable Excel cleanup failed")


def _verify_fictional_business(path, factory, *, fault_expected):
    """Independent, macro-disabled native readback of the injected fault."""
    before_hash = file_sha256(path)
    app = factory()
    book = None
    try:
        _configure(app)
        book = app.Workbooks.Open(
            str(path), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(book.ReadOnly):
            raise DisposableRecoveryError("Fictional business verifier was writable")
        business = book.Worksheets("FICTIONAL_BUSINESS")
        if (business.Cells(1, 1).Value2 != "FICTIONAL_ONLY"
                or business.Cells(2, 1).Formula != "=1+1"):
            raise DisposableRecoveryError("Fictional business formula or value changed")
        sheet_names = tuple(
            str(book.Worksheets(index).Name)
            for index in range(1, int(book.Worksheets.Count) + 1)
        )
        found = "FICTIONAL_INJECTED_FAULT" in sheet_names
        if found != fault_expected:
            raise DisposableRecoveryError("Fictional injected fault status differs")
        if fault_expected:
            fault = book.Worksheets("FICTIONAL_INJECTED_FAULT")
            if fault.Cells(1, 1).Value2 != "INJECTED_NONJOURNAL_CHANGE":
                raise DisposableRecoveryError("Fictional fault payload differs")
    finally:
        _close(app, book)
    if file_sha256(path) != before_hash:
        raise DisposableRecoveryError("Fictional workbook changed during readback")


def _terminal_fixture(candidate, terminal, rolled):
    """ZIP-only fictional end marker after the independent FAILED readback."""
    rows = _read_journal(candidate)
    if not rows or rows[-1][2] != Phase.FAILED:
        raise DisposableRecoveryError("Expected durable FAILED journal")
    next_rows = append_operation_journal(rows, rolled)
    if next_rows[:-1] != rows:
        raise DisposableRecoveryError("Fictional terminal prefix mismatch")
    parts, journal = _package_members(candidate, require_vba=False)
    rewritten = _journal_xml_for_history(parts[journal], next_rows)
    with ZipFile(candidate, "r") as source, ZipFile(terminal, "x") as output:
        for info in source.infolist():
            output.writestr(
                info, rewritten if info.filename == journal else parts[info.filename],
            )
    if _read_journal(terminal) != next_rows:
        raise DisposableRecoveryError("Fictional ROLLED_BACK readback mismatch")
    return next_rows


def run_fictional_full_recovery(
    output_dir: str | Path, *, excel_factory=None, native_terminal=False,
):
    """Create, mutate, independently reconstruct and verify a NEW workbook."""
    if type(native_terminal) is not bool:
        raise DisposableRecoveryError("Native terminal mode must be Boolean")
    folder = Path(output_dir).resolve()
    if (folder.exists() or not folder.parent.is_dir()
            or not folder.name.startswith("DIOMIL_SYNTHETIC_ROLLBACK_")):
        raise DisposableRecoveryError("Unused synthetic rollback directory required")
    factory = excel_factory or _excel
    folder.mkdir()
    original = folder / "fictional-source.xlsm"
    snapshot = folder / "fictional-prepared-snapshot.xlsm"
    failed_path = folder / "fictional-failed.xlsm"
    candidate = folder / "fictional-recovery-candidate.xlsm"
    terminal = folder / "fictional-rollback-terminal-zip-only.xlsm"
    excel_terminal = folder / "fictional-rollback-terminal-native.xlsm"

    app = book = None
    try:
        app = factory()
        _configure(app)
        book = app.Workbooks.Add()
        business = book.Worksheets(1)
        business.Name = "FICTIONAL_BUSINESS"
        business.Cells(1, 1).Value2 = "FICTIONAL_ONLY"
        business.Cells(2, 1).Formula = "=1+1"
        ensure_daily_input_journal_sheet(book, save_after_create=False)
        book.SaveAs(str(original), FileFormat=52)
        op = DailyInputOperation(
            operation_id="FICTIONAL-FULL-RECOVERY",
            source_sha256=file_sha256(original),
            service_date="2026-12-18",
        )
        if not stage_native_operation_revision_with_prefix(
            book, op, expected_prior_rows=(),
        ):
            raise DisposableRecoveryError("PREPARED append missing")
        prepared_rows = read_native_journal_rows(book.Worksheets("DAILY_INPUT_JOURNAL"))
        book.Save()
    finally:
        if app is not None:
            _close(app, book)
    app = book = None

    _copy_exclusive(original, snapshot)
    _copy_exclusive(snapshot, failed_path)
    snapshot_sha = file_sha256(snapshot)
    verify_native_excel_readonly(snapshot, prepared_rows, excel_factory=factory)
    _verify_fictional_business(snapshot, factory, fault_expected=False)

    try:
        app, book = _open_mutable(failed_path, factory)
        if read_native_journal_rows(book.Worksheets("DAILY_INPUT_JOURNAL")) != prepared_rows:
            raise DisposableRecoveryError("Failed fixture journal prefix changed")
        fault = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
        fault.Name = "FICTIONAL_INJECTED_FAULT"
        fault.Cells(1, 1).Value2 = "INJECTED_NONJOURNAL_CHANGE"
        failed_op = advance_daily_input_operation(
            op, Phase.FAILED, failure_code="FICTIONAL_FAULT_INJECTION",
        )
        if not stage_native_operation_revision_with_prefix(
            book, failed_op, expected_prior_rows=prepared_rows,
        ):
            raise DisposableRecoveryError("FAILED revision missing")
        failed_rows = read_native_journal_rows(book.Worksheets("DAILY_INPUT_JOURNAL"))
        book.Save()
    finally:
        if app is not None:
            _close(app, book)
    app = book = None

    verify_native_excel_readonly(failed_path, failed_rows, excel_factory=factory)
    _verify_fictional_business(failed_path, factory, fault_expected=True)
    source_parts, _ = _package_members(snapshot, require_vba=False)
    failed_parts, _ = _package_members(failed_path, require_vba=False)
    if (source_parts.keys() == failed_parts.keys()
            and all(source_parts[k] == failed_parts[k] for k in source_parts)):
        raise DisposableRecoveryError("Fictional workbook mutation was not durable")
    # The same reusable parent-owned candidate/readback boundary used by the
    # future H10 coordinator is exercised here on isolated fictional bytes.
    result = prepare_verified_recovery_candidate(
        snapshot, failed_path, candidate,
        expected_snapshot_sha256=snapshot_sha,
        excel_factory=factory, require_vba=False,
    )
    before_terminal = audit_restored_business_state_before_rollback(
        snapshot, candidate, expected_snapshot_sha256=snapshot_sha,
        require_vba=False,
    )
    _verify_fictional_business(candidate, factory, fault_expected=False)
    rolled = advance_daily_input_operation(
        failed_op, Phase.ROLLED_BACK, rollback_verified=True,
    )
    terminal_rows = _terminal_fixture(candidate, terminal, rolled)
    final = audit_full_workbook_rollback(
        snapshot, terminal, expected_snapshot_sha256=snapshot_sha,
        require_vba=False,
    )
    verify_native_excel_readonly(terminal, terminal_rows, excel_factory=factory)
    _verify_fictional_business(terminal, factory, fault_expected=False)
    if (file_sha256(snapshot) != snapshot_sha
            or file_sha256(candidate) != result.candidate_sha256
            or before_terminal.checked_nonjournal_parts != final.checked_nonjournal_parts):
        raise DisposableRecoveryError("Snapshot, candidate or package readback changed")
    if native_terminal:
        native_result = append_fictional_terminal_in_excel(
            snapshot, candidate, excel_terminal,
            expected_snapshot_sha256=snapshot_sha,
            excel_factory=factory,
        )
        if native_result.nonjournal_members_matched != final.checked_nonjournal_parts:
            raise DisposableRecoveryError(
                "Native Excel terminal package differs from strict ZIP rollback"
            )
    return final.checked_nonjournal_parts


def main(argv=None):
    parser = argparse.ArgumentParser(description="Fictional workbook recovery only")
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--native-terminal", action="store_true",
                        help="Also test new fictional terminal through an actual Excel Save")
    args = parser.parse_args(argv)
    try:
        checked = run_fictional_full_recovery(
            args.output_dir, native_terminal=args.native_terminal,
        )
    except Exception:
        print("SAFETY STOP: FICTIONAL FULL WORKBOOK RECOVERY FAILED")
        print("PRESERVE_CREATED_OUTPUT=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("SYNTHETIC_FULL_WORKBOOK_RECOVERY_NATIVE=GREEN")
    print("NONJOURNAL_PACKAGE_MEMBERS_MATCHED=" + str(checked))
    print("FAILED_AND_TERMINAL_NATIVE_READBACK=GREEN")
    print("ROLLED_BACK_MARKER=FICTIONAL_ZIP_ONLY")
    if args.native_terminal:
        print("FICTIONAL_NATIVE_TERMINAL_SAVE_REOPEN=GREEN")
        print("ROLLED_BACK_MARKER_NATIVE=FICTIONAL_ONLY")
    print("OPERATION_LEVEL_VBA_ROLLBACK=NOT_TESTED")
    print("PRODUCTION_APPLY_INVOKED=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
