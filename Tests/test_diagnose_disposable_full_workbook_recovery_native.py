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
    assert 'verify_native_excel_readonly(terminal, terminal_rows' in source
