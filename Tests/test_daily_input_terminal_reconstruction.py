from pathlib import Path
from shutil import copyfile

import pytest
from openpyxl import Workbook, load_workbook

from rehab_excel import daily_input_terminal_reconstruction as terminal
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_journal import JOURNAL_HEADERS, JOURNAL_SHEET, _row
from rehab_excel.daily_input_operation import (
    DailyInputOperation, DailyInputOperationPhase as Phase, advance_daily_input_operation,
)
from rehab_excel.daily_input_rollback_candidate import build_rollback_candidate
from rehab_excel.daily_input_full_rollback_audit import (
    _read_journal, audit_full_workbook_rollback, FullRollbackAuditError,
)


def fixture_files(tmp_path):
    folder = tmp_path / "DIOMIL_SYNTHETIC_ROLLBACK_TEST"
    folder.mkdir()
    snapshot, failed, candidate, witness, output = (
        folder / ("fictional-" + name + ".xlsm")
        for name in ("prepared", "failed", "candidate", "witness", "terminal")
    )
    op = DailyInputOperation("FICTIONAL-TEST", "a" * 64, "2026-12-19")
    bad = advance_daily_input_operation(op, Phase.FAILED, failure_code="FAULT")
    rolled = advance_daily_input_operation(bad, Phase.ROLLED_BACK, rollback_verified=True)
    wb = Workbook()
    wb.active.title = "FICTIONAL_BUSINESS"
    wb.active["A1"] = "ORIGINAL"
    wb.active["A2"] = "=1+1"
    ws = wb.create_sheet(JOURNAL_SHEET)
    ws.append(JOURNAL_HEADERS)
    ws.append(_row(op))
    ws.protection.sheet = True
    ws.sheet_state = "veryHidden"
    wb.save(snapshot)
    ws.append(_row(bad))
    wb.active["A1"] = "MUTATED"
    wb.save(failed)
    wb.close()
    digest = file_sha256(snapshot)
    build_rollback_candidate(snapshot, failed, candidate,
                             expected_snapshot_sha256=digest, require_vba=False)
    copyfile(candidate, witness)
    wb = load_workbook(witness)
    wb[JOURNAL_SHEET].append(_row(rolled))
    # Simulate even a true business change in scratch, not just serialization.
    # No nonjournal information from this witness may reach the final file.
    wb.active["A1"] = "WITNESS_DISCARDED"
    wb.active["A2"] = "=0"
    wb.save(witness)
    wb.close()
    return snapshot, candidate, witness, output, digest


def run(paths):
    snapshot, candidate, witness, output, digest = paths
    return terminal.reconstruct_verified_terminal_candidate(
        snapshot, candidate, witness, output,
        expected_snapshot_sha256=digest, require_vba=False,
    )


def test_native_witness_drift_discarded_with_exact_terminal_and_three_reopens(
    tmp_path, monkeypatch,
):
    paths = fixture_files(tmp_path)
    snapshot, candidate, witness, output, digest = paths
    original = {p: p.read_bytes() for p in paths[:3]}
    calls = []

    def native(path, rows, *, excel_factory):
        calls.append(path)
        assert _read_journal(path) == rows
        return "16.0"

    monkeypatch.setattr(terminal, "verify_native_excel_readonly", native)
    with pytest.raises(FullRollbackAuditError):
        audit_full_workbook_rollback(snapshot, witness,
                                    expected_snapshot_sha256=digest, require_vba=False)
    result = run(paths)
    assert calls == [candidate, witness, output]
    assert result.output_sha256 == file_sha256(output)
    assert result.nonjournal_members_matched > 5
    assert _read_journal(output) == _read_journal(witness)
    assert all(p.read_bytes() == data for p, data in original.items())
    wb = load_workbook(output)
    try:
        assert wb.active["A1"].value == "ORIGINAL"
        assert wb.active["A2"].value == "=1+1"
    finally:
        wb.close()
    assert not hasattr(result, "rollback_verified")


def test_missing_terminal_append_rejected_without_output(tmp_path, monkeypatch):
    paths = fixture_files(tmp_path)
    snapshot, candidate, witness, output, digest = paths
    copyfile(candidate, witness)
    monkeypatch.setattr(terminal, "verify_native_excel_readonly",
                        lambda *a, **k: pytest.fail("Native open too early"))
    with pytest.raises(terminal.TerminalRecoveryError, match="exact terminal append"):
        run(paths)
    assert not output.exists()


def test_existing_output_not_overwritten(tmp_path, monkeypatch):
    paths = fixture_files(tmp_path)
    output = paths[3]
    output.write_bytes(b"EXISTING")
    monkeypatch.setattr(terminal, "verify_native_excel_readonly",
                        lambda *a, **k: pytest.fail("Native open too early"))
    with pytest.raises(terminal.TerminalRecoveryError, match="NEW output"):
        run(paths)
    assert output.read_bytes() == b"EXISTING"


def test_final_native_failure_preserves_created_candidate_but_returns_no_proof(
    tmp_path, monkeypatch,
):
    paths = fixture_files(tmp_path)
    snapshot, candidate, witness, output, digest = paths
    def native(path, rows, *, excel_factory):
        if path == output:
            raise RuntimeError("PRIVATE")
        return "16.0"
    monkeypatch.setattr(terminal, "verify_native_excel_readonly", native)
    with pytest.raises(terminal.TerminalRecoveryError) as caught:
        run(paths)
    assert "PRIVATE" not in str(caught.value)
    assert output.is_file()
    assert audit_full_workbook_rollback(
        snapshot, output, expected_snapshot_sha256=digest, require_vba=False,
    ).restored_journal_revisions == 3


def test_native_witness_changed_during_readback_rejected(tmp_path, monkeypatch):
    paths = fixture_files(tmp_path)
    witness, output = paths[2:4]
    def native(path, rows, *, excel_factory):
        if path == witness:
            with path.open("ab") as stream:
                stream.write(b"changed")
        return "16.0"
    monkeypatch.setattr(terminal, "verify_native_excel_readonly", native)
    with pytest.raises(terminal.TerminalRecoveryError, match="evidence changed"):
        run(paths)
    assert not output.exists()
