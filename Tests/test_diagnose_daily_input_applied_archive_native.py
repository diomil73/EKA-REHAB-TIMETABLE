"""Self-contained native applied archive diagnostic must never overwrite inputs."""
import pytest

from tools import diagnose_daily_input_applied_archive_native as diagnostic


def test_applied_archive_probe_refuses_existing_file_before_excel(tmp_path):
    path = tmp_path / "DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_EXISTING.xlsx"
    path.write_bytes(b"DO-NOT-CHANGE")
    with pytest.raises(diagnostic.SyntheticArchiveNativeError):
        diagnostic.run_synthetic_applied_archive(
            path, excel_factory=lambda: pytest.fail("Excel started"),
        )
    assert path.read_bytes() == b"DO-NOT-CHANGE"


def test_applied_archive_probe_refuses_wrong_name_or_extension(tmp_path):
    paths = (
        tmp_path / "patient-source.xlsx",
        tmp_path / "DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_BAD.xlsx",
        tmp_path / "missing" / "DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_BAD.xlsx",
    )
    for path in paths:
        with pytest.raises(diagnostic.SyntheticArchiveNativeError):
            diagnostic.run_synthetic_applied_archive(
                path, excel_factory=lambda: pytest.fail("Excel started"),
            )
        assert not path.exists()


def test_applied_archive_probe_retains_output_on_failed_independent_readback(
    tmp_path, monkeypatch,
):
    path = tmp_path / "DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_FAILED.xlsx"
    invoked = []
    def fail(source, *, expected_update, excel_factory):
        invoked.append((source, expected_update))
        raise RuntimeError("PRIVATE FICTIONAL DIAGNOSTIC")
    monkeypatch.setattr(diagnostic, "verify_applied_archive_native_readonly", fail)
    with pytest.raises(RuntimeError):
        diagnostic.run_synthetic_applied_archive(path, excel_factory=object())
    assert path.is_file() and path.stat().st_size > 100
    assert invoked and invoked[0][0] == path


def test_applied_archive_cli_redacts_private_failure_detail(tmp_path, monkeypatch, capsys):
    path = tmp_path / "DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_PRIVATE.xlsx"
    monkeypatch.setattr(
        diagnostic, "run_synthetic_applied_archive",
        lambda path: (_ for _ in ()).throw(RuntimeError("PRIVATE_DETAIL")),
    )
    assert diagnostic.main(["--output", str(path)]) == 2
    output = capsys.readouterr().out
    assert "PRESERVE_CREATED_OUTPUT=YES" in output
    assert "PRIVATE_DETAIL" not in output
    assert "PRODUCTION_APPLY_INVOKED=NO" in output
