"""Fictional terminal Excel writer remains isolated and fail-closed."""
from hashlib import sha256

import pytest

from rehab_excel import daily_input_fictional_native_terminal as native
from rehab_excel.daily_input_journal import append_operation_journal
from rehab_excel.daily_input_operation import (
    DailyInputOperation, DailyInputOperationPhase as Phase,
    advance_daily_input_operation,
)


def _paths(tmp_path):
    folder = tmp_path / "DIOMIL_SYNTHETIC_ROLLBACK_001"
    folder.mkdir()
    snapshot = folder / "fictional-prepared.xlsm"
    candidate = folder / "fictional-recovery.xlsm"
    terminal = folder / "fictional-native-terminal.xlsm"
    snapshot.write_bytes(b"SNAPSHOT_FICTIONAL")
    candidate.write_bytes(b"RECOVERED_FICTIONAL")
    return snapshot, candidate, terminal, sha256(snapshot.read_bytes()).hexdigest()


def test_refuse_existing_output_and_preserve_sources(tmp_path):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    terminal.write_bytes(b"ORIGINAL")
    with pytest.raises(native.FictionalNativeTerminalError):
        native.append_fictional_terminal_in_excel(
            snapshot, candidate, terminal,
            expected_snapshot_sha256=digest, excel_factory=lambda: pytest.fail("Excel"),
        )
    assert terminal.read_bytes() == b"ORIGINAL"
    assert snapshot.read_bytes() == b"SNAPSHOT_FICTIONAL"
    assert candidate.read_bytes() == b"RECOVERED_FICTIONAL"


def test_refuse_nonfictional_path_before_open(tmp_path):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    wrong = tmp_path / "production.xlsm"
    with pytest.raises(native.FictionalNativeTerminalError, match="isolated"):
        native.append_fictional_terminal_in_excel(
            snapshot, candidate, wrong,
            expected_snapshot_sha256=digest, excel_factory=lambda: pytest.fail("Excel"),
        )
    assert not wrong.exists()


def test_refuse_invalid_snapshot_digest_before_workbook_copy(tmp_path):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    with pytest.raises(native.FictionalNativeTerminalError, match="digest"):
        native.append_fictional_terminal_in_excel(
            snapshot, candidate, terminal,
            expected_snapshot_sha256="b" * 64, excel_factory=lambda: pytest.fail("Excel"),
        )
    assert not terminal.exists()


def test_refuse_dangling_symlink_destination(tmp_path):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    target = tmp_path / "unsafe-redirected.xlsm"
    try:
        terminal.symlink_to(target)
    except (OSError, NotImplementedError):
        pytest.skip("Symlink unsupported")
    with pytest.raises(native.FictionalNativeTerminalError, match="Symlink"):
        native.append_fictional_terminal_in_excel(
            snapshot, candidate, terminal,
            expected_snapshot_sha256=digest, excel_factory=lambda: pytest.fail("Excel"),
        )
    assert terminal.is_symlink() and not target.exists()


class _Sheet:
    pass


class _Book:
    ReadOnly = False

    def __init__(self):
        self.closed = False
        self.saved = False

    def Worksheets(self, name):
        assert name == "DAILY_INPUT_JOURNAL"
        return _Sheet()

    def Save(self):
        self.saved = True

    def Close(self, SaveChanges):
        assert SaveChanges is False
        self.closed = True


class _Excel:
    def __init__(self):
        self.Workbooks = self
        self.book = _Book()
        self.quit_called = False

    def Open(self, filename, **kwargs):
        assert kwargs["ReadOnly"] is False
        assert kwargs["UpdateLinks"] == 0
        assert self.AutomationSecurity == 3
        assert self.EnableEvents is False
        return self.book

    def Quit(self):
        self.quit_called = True


def test_terminal_requires_native_save_and_strict_final_package_readback(
    tmp_path, monkeypatch,
):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    op = DailyInputOperation("FICTIONAL", "a" * 64, "2026-12-18")
    failed = advance_daily_input_operation(op, Phase.FAILED, failure_code="FAULT")
    rolled = advance_daily_input_operation(failed, Phase.ROLLED_BACK, rollback_verified=True)
    history = append_operation_journal(
        append_operation_journal((), op), failed,
    )
    appended = append_operation_journal(history, rolled)
    monkeypatch.setattr(native, "_read_journal",
                        lambda path: appended if path == terminal else history)
    events = []
    monkeypatch.setattr(
        native, "audit_restored_business_state_before_rollback",
        lambda *a, **k: events.append("preaudit"),
    )
    monkeypatch.setattr(
        native, "read_native_journal_rows", lambda sheet: history,
    )
    monkeypatch.setattr(
        native, "stage_native_operation_revision_with_prefix",
        lambda book, operation, *, expected_prior_rows: (
            events.append("stage") or
            (operation == rolled and expected_prior_rows == history)
        ),
    )
    monkeypatch.setattr(
        native, "verify_native_excel_readonly",
        lambda path, rows, *, excel_factory: (
            events.append("native_reopen") or "16.0"
        ),
    )
    from rehab_excel.daily_input_full_rollback_audit import FullRollbackAudit
    monkeypatch.setattr(
        native, "audit_full_workbook_rollback",
        lambda *a, **k: FullRollbackAudit(
            snapshot_sha256=digest,
            restored_sha256=sha256(terminal.read_bytes()).hexdigest(),
            checked_nonjournal_parts=11,
            original_journal_revisions=1,
            restored_journal_revisions=3,
        ),
    )
    excel = _Excel()
    result = native.append_fictional_terminal_in_excel(
        snapshot, candidate, terminal, expected_snapshot_sha256=digest,
        excel_factory=lambda: excel,
    )
    assert events == ["preaudit", "stage", "native_reopen"]
    assert result.nonjournal_members_matched == 11
    assert excel.book.saved and excel.book.closed and excel.quit_called
    assert candidate.read_bytes() == b"RECOVERED_FICTIONAL"
    assert terminal.read_bytes() == b"RECOVERED_FICTIONAL"
    assert not hasattr(result, "rollback_verified")


def test_failure_does_not_remove_fictional_output_or_claim_recovery(
    tmp_path, monkeypatch,
):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    op = DailyInputOperation("FICTIONAL", "a" * 64, "2026-12-18")
    failed = advance_daily_input_operation(op, Phase.FAILED, failure_code="FAULT")
    monkeypatch.setattr(
        native, "audit_restored_business_state_before_rollback", lambda *a, **k: None,
    )
    monkeypatch.setattr(native, "_read_journal", lambda path: (("FICTIONAL",),))
    monkeypatch.setattr(native, "decode_operation_journal", lambda rows: (op, failed))
    excel = _Excel()
    def fail():
        raise RuntimeError("PRIVATE_DATA")
    with pytest.raises(native.FictionalNativeTerminalError) as caught:
        native.append_fictional_terminal_in_excel(
            snapshot, candidate, terminal, expected_snapshot_sha256=digest,
            excel_factory=fail,
        )
    assert "PRIVATE_DATA" not in str(caught.value)
    assert terminal.read_bytes() == b"RECOVERED_FICTIONAL"
    assert snapshot.read_bytes() == b"SNAPSHOT_FICTIONAL"


def test_native_excel_terminal_save_rejected_if_nonjournal_package_changes(
    tmp_path, monkeypatch,
):
    snapshot, candidate, terminal, digest = _paths(tmp_path)
    op = DailyInputOperation("FICTIONAL", "a" * 64, "2026-12-18")
    failed = advance_daily_input_operation(op, Phase.FAILED, failure_code="FAULT")
    rolled = advance_daily_input_operation(failed, Phase.ROLLED_BACK, rollback_verified=True)
    history = append_operation_journal(
        append_operation_journal((), op), failed,
    )
    terminal_history = append_operation_journal(history, rolled)
    monkeypatch.setattr(
        native, "_read_journal",
        lambda path: terminal_history if path == terminal else history,
    )
    monkeypatch.setattr(
        native, "audit_restored_business_state_before_rollback",
        lambda *args, **kwargs: None,
    )
    monkeypatch.setattr(native, "read_native_journal_rows", lambda ws: history)
    monkeypatch.setattr(native, "stage_native_operation_revision_with_prefix",
                        lambda *args, **kwargs: True)
    monkeypatch.setattr(native, "verify_native_excel_readonly",
                        lambda *args, **kwargs: "16.0")
    def altered_package(*args, **kwargs):
        raise RuntimeError("NONJOURNAL_PACKAGE_DRIFT")

    monkeypatch.setattr(native, "audit_full_workbook_rollback", altered_package)
    excel = _Excel()
    with pytest.raises(native.FictionalNativeTerminalError) as caught:
        native.append_fictional_terminal_in_excel(
            snapshot, candidate, terminal,
            expected_snapshot_sha256=digest, excel_factory=lambda: excel,
        )
    assert "NONJOURNAL_PACKAGE_DRIFT" not in str(caught.value)
    assert excel.book.saved and excel.book.closed and excel.quit_called
    assert terminal.is_file()
    assert snapshot.read_bytes() == b"SNAPSHOT_FICTIONAL"
    assert candidate.read_bytes() == b"RECOVERED_FICTIONAL"


def test_fictional_terminal_never_calls_live_vba_or_promotes_candidate():
    from pathlib import Path
    source = Path(native.__file__).read_text(encoding="utf-8")
    assert "Application.Run" not in source
    assert "ApplyDailyInputPreview" not in source
    assert "DailyInputJournalApplyEnabled" not in source
    assert "os.replace(" not in source
    assert ".replace(" not in source
    assert "terminal.open(\"xb\")" in source
    assert "workbook.Save()" in source
    assert "verify_native_excel_readonly(" in source
    assert "audit_full_workbook_rollback(" in source
