"""Never destroy synthetic rollback forensics after a failed native diagnostic."""
import pytest

from tools.diagnose_daily_input_full_rollback_native import (
    _preserve_failed_synthetic_artifacts,
)


def test_failed_native_diagnostic_preserves_generated_artifacts(tmp_path):
    created = None
    with pytest.raises(RuntimeError, match="FICTIONAL"):
        with _preserve_failed_synthetic_artifacts(tmp_path) as folder:
            created = folder
            (folder / "failed-fixture.xlsm").write_bytes(b"FICTIONAL-ONLY")
            raise RuntimeError("FICTIONAL TEST FAILURE")
    assert created is not None
    assert (created / "failed-fixture.xlsm").read_bytes() == b"FICTIONAL-ONLY"


def test_successful_native_diagnostic_cleans_disposable_scratch(tmp_path):
    with _preserve_failed_synthetic_artifacts(tmp_path) as folder:
        (folder / "success-fixture.xlsm").write_bytes(b"FICTIONAL-ONLY")
    assert not folder.exists()


def test_interrupted_native_diagnostic_does_not_destroy_forensics(tmp_path):
    created = None
    with pytest.raises(KeyboardInterrupt):
        with _preserve_failed_synthetic_artifacts(tmp_path) as folder:
            created = folder
            (folder / "interrupted-fixture.xlsm").write_bytes(b"FICTIONAL-ONLY")
            raise KeyboardInterrupt()
    assert created is not None
    assert (created / "interrupted-fixture.xlsm").read_bytes() == b"FICTIONAL-ONLY"
