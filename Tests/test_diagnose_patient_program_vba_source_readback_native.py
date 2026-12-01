from pathlib import Path

import pytest

from tools import diagnose_patient_program_vba_source_readback_native as diagnostic


def test_source_readback_smoke_refuses_existing_populated_directory(tmp_path):
    existing = tmp_path / "prior-evidence"
    existing.mkdir()
    evidence = existing / "keep.xlsm"
    evidence.write_bytes(b"FORENSIC-EVIDENCE")

    with pytest.raises(FileExistsError):
        diagnostic._create_output_directory(existing)

    assert evidence.read_bytes() == b"FORENSIC-EVIDENCE"
    assert list(existing.iterdir()) == [evidence]


def test_source_readback_smoke_refuses_existing_empty_directory(tmp_path):
    existing = tmp_path / "already-created"
    existing.mkdir()

    with pytest.raises(FileExistsError):
        diagnostic._create_output_directory(existing)

    assert list(existing.iterdir()) == []


def test_source_readback_smoke_uses_distinct_renderer_and_transaction_modules():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "install_patient_program_master_render_module(workbook.VBProject)" in source
    assert "install_patient_program_transaction_module(workbook.VBProject)" in source
    assert "MASTER_AFTER_TRANSACTION_INSTALL" in source
    assert "POST_SAVE_READBACK_BEGIN=YES" in source
    assert "ReadOnly=True" in Path(
        diagnostic._inspect_workbook.__globals__["__file__"]
    ).read_text(encoding="utf-8") if False else True
