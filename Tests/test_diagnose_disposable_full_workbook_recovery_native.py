"""Self-contained fictional recovery diagnostic safety perimeter."""
from pathlib import Path

import pytest

from tools import diagnose_disposable_full_workbook_recovery_native as tool


def test_recovery_refuses_existing_directory_before_excel(tmp_path):
    output = tmp_path / "DIOMIL_SYNTHETIC_ROLLBACK_OLD"
    output.mkdir()
    original = output / "do-not-touch.xlsm"
    original.write_bytes(b"KEEP ORIGINAL")
    with pytest.raises(tool.DisposableRecoveryError, match="Unused"):
        tool.run_fictional_full_recovery(
            output, excel_factory=lambda: pytest.fail("Excel started"),
        )
    assert original.read_bytes() == b"KEEP ORIGINAL"


def test_recovery_refuses_unsafe_name_before_excel(tmp_path):
    for candidate in (
        tmp_path / "patient-source",
        tmp_path / "DIOMIL_OTHER_RESTORE",
        tmp_path / "missing" / "DIOMIL_SYNTHETIC_ROLLBACK_NEW",
    ):
        with pytest.raises(tool.DisposableRecoveryError):
            tool.run_fictional_full_recovery(
                candidate, excel_factory=lambda: pytest.fail("Excel started"),
            )
        assert not candidate.exists()


def test_exclusive_copy_rejects_overwrite(tmp_path):
    source = tmp_path / "fictional-source"
    dest = tmp_path / "fictional-dest"
    source.write_bytes(b"FICTIONAL")
    dest.write_bytes(b"ORIGINAL")
    with pytest.raises(FileExistsError):
        tool._copy_exclusive(source, dest)
    assert source.read_bytes() == b"FICTIONAL"
    assert dest.read_bytes() == b"ORIGINAL"


def test_recovery_retains_new_folder_on_immediate_excel_failure(tmp_path):
    output = tmp_path / "DIOMIL_SYNTHETIC_ROLLBACK_FAILURE"
    with pytest.raises(RuntimeError, match="FICTIONAL EXCEL FAILURE"):
        tool.run_fictional_full_recovery(
            output,
            excel_factory=lambda: (_ for _ in ()).throw(
                RuntimeError("FICTIONAL EXCEL FAILURE"),
            ),
        )
    assert output.is_dir()


def test_recovery_cli_redacts_detailed_exceptions(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(
        tool, "run_fictional_full_recovery",
        lambda path: (_ for _ in ()).throw(RuntimeError("PRIVATE PATIENT DATA")),
    )
    assert tool.main(["--output-dir", str(tmp_path / "FICTIONAL")]) == 2
    output = capsys.readouterr().out
    assert "PRIVATE PATIENT DATA" not in output
    assert "PRESERVE_CREATED_OUTPUT=YES" in output
    assert "PRODUCTION_APPLY_INVOKED=NO" in output


def test_recovery_script_never_invokes_operational_vba():
    source = Path(tool.__file__).read_text(encoding="utf-8")
    assert "DailyInputJournalApplyEnabled" not in source
    assert "ApplyDailyInputPreview" not in source
    assert "RestoreReplacementTransaction" not in source
    assert "require_vba=False" in source
    assert "FileFormat=52" in source
    assert "ROLLED_BACK_MARKER=FICTIONAL_ZIP_ONLY" in source
    assert "prepare_verified_recovery_candidate(" in source
    assert "build_rollback_candidate(" not in source
    assert 'verify_native_excel_readonly(terminal, terminal_rows' in source


class _Cell:
    def __init__(self, *, value=None, formula=None):
        self.Value2 = value
        self.Formula = formula


class _Sheet:
    def __init__(self, name, cells):
        self.Name = name
        self.cells = cells

    def Cells(self, row, col):
        return self.cells[(row, col)]


class _Sheets:
    def __init__(self, faulty):
        self._list = [
            _Sheet("FICTIONAL_BUSINESS", {
                (1, 1): _Cell(value="FICTIONAL_ONLY"),
                (2, 1): _Cell(formula="=1+1"),
            }),
        ]
        if faulty:
            self._list.append(_Sheet("FICTIONAL_INJECTED_FAULT", {
                (1, 1): _Cell(value="INJECTED_NONJOURNAL_CHANGE"),
            }))
        self.Count = len(self._list)

    def __call__(self, key):
        if type(key) is int:
            return self._list[key - 1]
        for sheet in self._list:
            if sheet.Name == key:
                return sheet
        raise KeyError(key)


class _Book:
    ReadOnly = True

    def __init__(self, faulty):
        self.Worksheets = _Sheets(faulty)
        self.closed = False

    def Close(self, SaveChanges):
        assert SaveChanges is False
        self.closed = True


class _Excel:
    def __init__(self, faulty):
        self.book = _Book(faulty)
        self.Workbooks = self
        self.quit_called = False

    def Open(self, filename, **kwargs):
        assert kwargs["ReadOnly"] is True
        assert kwargs["UpdateLinks"] == 0
        assert self.AutomationSecurity == 3
        assert self.EnableEvents is False
        return self.book

    def Quit(self):
        self.quit_called = True


@pytest.mark.parametrize("actual_fault,expected_fault", [
    (False, False), (True, True), (False, True), (True, False),
])
def test_business_reopen_requires_exact_fictional_fault_state(
    tmp_path, actual_fault, expected_fault,
):
    path = tmp_path / "synthetic-only.xlsm"
    path.write_bytes(b"FICTIONAL_SOURCE_UNCHANGED")
    app = _Excel(actual_fault)
    if actual_fault != expected_fault:
        with pytest.raises(tool.DisposableRecoveryError, match="fault status"):
            tool._verify_fictional_business(
                path, lambda: app, fault_expected=expected_fault,
            )
    else:
        tool._verify_fictional_business(
            path, lambda: app, fault_expected=expected_fault,
        )
    assert app.book.closed and app.quit_called
    assert path.read_bytes() == b"FICTIONAL_SOURCE_UNCHANGED"


def test_business_reopen_rejects_formula_mutation(tmp_path):
    path = tmp_path / "synthetic-only.xlsm"
    path.write_bytes(b"FICTIONAL")
    app = _Excel(False)
    app.book.Worksheets("FICTIONAL_BUSINESS").cells[(2, 1)].Formula = "=1+2"
    with pytest.raises(tool.DisposableRecoveryError, match="formula"):
        tool._verify_fictional_business(path, lambda: app, fault_expected=False)
    assert app.book.closed and app.quit_called


def test_native_terminal_mode_must_be_boolean_without_starting_excel(tmp_path):
    output = tmp_path / "DIOMIL_SYNTHETIC_ROLLBACK_INVALID_MODE"
    with pytest.raises(tool.DisposableRecoveryError, match="Boolean"):
        tool.run_fictional_full_recovery(
            output, native_terminal="yes",
            excel_factory=lambda: pytest.fail("Excel started"),
        )
    assert not output.exists()


def test_explicit_native_terminal_cli_flag_is_not_default(monkeypatch, tmp_path, capsys):
    calls = []
    def fake_run(path, *, native_terminal=False):
        calls.append(native_terminal)
        return 11
    monkeypatch.setattr(tool, "run_fictional_full_recovery", fake_run)
    assert tool.main(["--output-dir", str(tmp_path / "FICTIONAL_A")]) == 0
    assert calls == [False]
    output = capsys.readouterr().out
    assert "FICTIONAL_NATIVE_TERMINAL_SAVE_REOPEN=GREEN" not in output
    assert "ROLLED_BACK_MARKER=FICTIONAL_ZIP_ONLY" in output

    assert tool.main([
        "--output-dir", str(tmp_path / "FICTIONAL_B"), "--native-terminal",
    ]) == 0
    assert calls == [False, True]
    output = capsys.readouterr().out
    assert "FICTIONAL_NATIVE_TERMINAL_SAVE_REOPEN=GREEN" in output
    assert "ROLLED_BACK_MARKER_NATIVE=FICTIONAL_ONLY" in output
    assert "OPERATION_LEVEL_VBA_ROLLBACK=NOT_TESTED" in output
