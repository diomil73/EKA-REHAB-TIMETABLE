"""Preflight safety checks for fictional-only native journal persistence."""
import pytest
from tools.diagnose_daily_input_journal_revisions_native import (
    SyntheticNativeJournalError,
    run_disposable_native_journal_check,
    main,
)


def test_refuses_existing_workbook_without_launching_excel(tmp_path):
    path = tmp_path / "existing.xlsx"
    path.write_bytes(b"KEEP ORIGINAL")
    with pytest.raises(SyntheticNativeJournalError, match="Unused"):
        run_disposable_native_journal_check(
            path, excel_factory=lambda: pytest.fail("Excel started"),
        )
    assert path.read_bytes() == b"KEEP ORIGINAL"


def test_refuses_wrong_extension_and_missing_folder(tmp_path):
    for path in (tmp_path / "trial.xlsm", tmp_path / "missing" / "trial.xlsx"):
        with pytest.raises(SyntheticNativeJournalError):
            run_disposable_native_journal_check(
                path, excel_factory=lambda: pytest.fail("Excel started"),
            )
        assert not path.exists()


def test_cli_safety_stop_does_not_disclose_path(tmp_path, capsys):
    path = tmp_path / "private_named_existing.xlsx"
    path.write_bytes(b"KEEP")
    assert main(["--output", str(path)]) == 2
    stdout = capsys.readouterr().out
    assert "SAFETY STOP" in stdout
    assert "private_named" not in stdout
    assert "PRODUCTION_APPLY_INVOKED=NO" in stdout
    assert path.read_bytes() == b"KEEP"
