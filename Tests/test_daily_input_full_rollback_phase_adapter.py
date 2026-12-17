"""Fictional-only tests for non-authorizing rollback report publication."""
from hashlib import sha256
from pathlib import Path

import pytest

from rehab_excel.daily_input_full_rollback_audit import FullRollbackAudit
from rehab_excel.daily_input_journal import append_operation_journal
from rehab_excel.daily_input_operation import (
    DailyInputOperation, DailyInputOperationPhase as Phase,
    advance_daily_input_operation,
)
from rehab_excel.daily_input_phase_evidence import EvidenceKind
from rehab_excel.daily_input_phase_verifier_contract import (
    PhaseVerifierNotImplementedError, decode_phase_verifier_report,
    validate_phase_verifier_report,
)
from rehab_excel import daily_input_full_rollback_phase_adapter as adapter


def _fixture(tmp_path, monkeypatch):
    snapshot = tmp_path / "fictional-prepared.xlsm"
    restored = tmp_path / "fictional-restored.xlsm"
    snapshot.write_bytes(b"FICTIONAL_PREPARED")
    restored.write_bytes(b"FICTIONAL_RESTORED")
    snapshot_hash = sha256(snapshot.read_bytes()).hexdigest()
    restored_hash = sha256(restored.read_bytes()).hexdigest()
    prepared = DailyInputOperation("FICTIONAL-ROLLBACK", "a" * 64, "2026-12-17")
    failed = advance_daily_input_operation(
        prepared, Phase.FAILED, failure_code="FICTIONAL_TEST_FAILURE",
    )
    rolled = advance_daily_input_operation(
        failed, Phase.ROLLED_BACK, rollback_verified=True,
    )
    rows = ()
    for op in (prepared, failed, rolled):
        rows = append_operation_journal(rows, op)
    audit = FullRollbackAudit(
        snapshot_sha256=snapshot_hash,
        restored_sha256=restored_hash,
        checked_nonjournal_parts=42,
        original_journal_revisions=1,
        restored_journal_revisions=3,
    )
    calls = []
    def strict_audit(source, target, *, expected_snapshot_sha256):
        calls.append("audit")
        assert source == snapshot and target == restored
        assert expected_snapshot_sha256 == snapshot_hash
        return audit
    def native(source, expected_rows, *, excel_factory):
        calls.append("native")
        assert source == restored and expected_rows == rows
        assert excel_factory is factory
        return "16.0"
    factory = object()
    monkeypatch.setattr(adapter, "audit_full_workbook_rollback", strict_audit)
    monkeypatch.setattr(adapter, "_read_journal", lambda source: rows)
    monkeypatch.setattr(adapter, "verify_native_excel_readonly", native)
    return snapshot, restored, snapshot_hash, failed, rolled, calls, factory


def test_rollback_report_requires_audit_then_native_readback(tmp_path, monkeypatch):
    snapshot, restored, digest, failed, rolled, calls, factory = _fixture(
        tmp_path, monkeypatch,
    )
    report_path = tmp_path / "rollback-report.json"
    report = adapter.create_full_rollback_phase_report(
        snapshot, restored, previous_operation=failed, operation=rolled,
        expected_snapshot_sha256=digest, evidence_root=tmp_path,
        report_path=report_path, report_id="FICTIONAL-ROLLBACK-REPORT",
        excel_factory=factory,
    )
    assert calls == ["audit", "native"]
    assert report.evidence_kind == EvidenceKind.FULL_WORKBOOK_ROLLBACK.value
    assert report.prepared_snapshot_sha256 == digest
    assert report.package_audit_sha256 is not None
    assert decode_phase_verifier_report(report_path.read_text().strip()) == report
    with pytest.raises(PhaseVerifierNotImplementedError):
        validate_phase_verifier_report(report, rolled, previous_operation=failed)


def test_wrong_operation_and_existing_report_fail_before_native_readback(tmp_path, monkeypatch):
    snapshot, restored, digest, failed, rolled, calls, factory = _fixture(
        tmp_path, monkeypatch,
    )
    report_path = tmp_path / "rollback-report.json"
    bad_pairs = ((failed, failed), (rolled, rolled))
    for before, after in bad_pairs:
        with pytest.raises(adapter.FullRollbackPhaseReportError):
            adapter.create_full_rollback_phase_report(
                snapshot, restored, previous_operation=before, operation=after,
                expected_snapshot_sha256=digest, evidence_root=tmp_path,
                report_path=report_path, report_id="FICTIONAL",
                excel_factory=factory,
            )
    assert not calls
    report_path.write_text("PRESERVE", encoding="utf-8")
    with pytest.raises(adapter.FullRollbackPhaseReportError):
        adapter.create_full_rollback_phase_report(
            snapshot, restored, previous_operation=failed, operation=rolled,
            expected_snapshot_sha256=digest, evidence_root=tmp_path,
            report_path=report_path, report_id="FICTIONAL",
            excel_factory=factory,
        )
    assert not calls
    assert report_path.read_text() == "PRESERVE"


def test_snapshot_mismatch_rejected_without_opening_excel(tmp_path, monkeypatch):
    snapshot, restored, digest, failed, rolled, calls, factory = _fixture(
        tmp_path, monkeypatch,
    )
    snapshot.write_bytes(b"CHANGED")
    with pytest.raises(adapter.FullRollbackPhaseReportError, match="snapshot"):
        adapter.create_full_rollback_phase_report(
            snapshot, restored, previous_operation=failed, operation=rolled,
            expected_snapshot_sha256=digest, evidence_root=tmp_path,
            report_path=tmp_path / "blocked.json", report_id="FICTIONAL",
            excel_factory=factory,
        )
    assert not calls
    assert not (tmp_path / "blocked.json").exists()


def test_native_reopen_failure_never_publishes_false_rollback(tmp_path, monkeypatch):
    snapshot, restored, digest, failed, rolled, calls, factory = _fixture(
        tmp_path, monkeypatch,
    )
    def fail(source, history, *, excel_factory):
        raise RuntimeError("PRIVATE_DATA_FORBIDDEN")
    monkeypatch.setattr(adapter, "verify_native_excel_readonly", fail)
    with pytest.raises(adapter.FullRollbackPhaseReportError) as caught:
        adapter.create_full_rollback_phase_report(
            snapshot, restored, previous_operation=failed, operation=rolled,
            expected_snapshot_sha256=digest, evidence_root=tmp_path,
            report_path=tmp_path / "blocked.json", report_id="FICTIONAL",
            excel_factory=factory,
        )
    assert "PRIVATE_DATA" not in str(caught.value)
    assert calls == ["audit"]
    assert not (tmp_path / "blocked.json").exists()
