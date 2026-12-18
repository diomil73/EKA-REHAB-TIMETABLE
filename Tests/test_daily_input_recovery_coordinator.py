"""Detached full-workbook recovery candidate orchestration, never promotion."""
from hashlib import sha256
from pathlib import Path

import pytest

from rehab_excel.daily_input_full_rollback_audit import FullRollbackAudit
from rehab_excel.daily_input_operation import (
    DailyInputOperation, DailyInputOperationPhase as Phase,
    advance_daily_input_operation,
)
from rehab_excel.daily_input_journal import append_operation_journal
from rehab_excel.daily_input_rollback_candidate import RollbackCandidate
from rehab_excel import daily_input_recovery_coordinator as recovery


def _files(tmp_path):
    snapshot = tmp_path / "prepared.xlsm"
    failed = tmp_path / "failed.xlsm"
    candidate = tmp_path / "candidate.xlsm"
    snapshot.write_bytes(b"FICTIONAL_SNAPSHOT_BYTES")
    failed.write_bytes(b"FICTIONAL_FAILED_BYTES")
    return snapshot, failed, candidate, sha256(snapshot.read_bytes()).hexdigest()


def _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest):
    actions = []
    failed_hash = sha256(failed.read_bytes()).hexdigest()
    prepared_op = DailyInputOperation("FICTIONAL", digest, "2026-12-18")
    failed_op = advance_daily_input_operation(
        prepared_op, Phase.FAILED, failure_code="FICTIONAL_FAILURE",
    )
    rows = append_operation_journal(
        append_operation_journal((), prepared_op), failed_op,
    )
    def journal(path):
        assert path in (snapshot, failed)
        actions.append("read_prepared" if path == snapshot else "read_failed")
        return rows[:1] if path == snapshot else rows
    def build(source, broken, output, *, expected_snapshot_sha256):
        assert (source, broken, output) == (snapshot, failed, candidate)
        assert expected_snapshot_sha256 == digest
        actions.append("build_candidate")
        candidate.write_bytes(b"FICTIONAL_RESTORED_CANDIDATE")
        return RollbackCandidate(
            candidate_path=candidate,
            candidate_sha256=sha256(candidate.read_bytes()).hexdigest(),
            source_snapshot_sha256=digest,
            failed_workbook_sha256=failed_hash,
            nonjournal_parts_preserved=11,
        )
    def audit(source, result, *, expected_snapshot_sha256):
        assert (source, result) == (snapshot, candidate)
        assert expected_snapshot_sha256 == digest
        actions.append("audit_candidate")
        return FullRollbackAudit(
            snapshot_sha256=digest,
            restored_sha256=sha256(candidate.read_bytes()).hexdigest(),
            checked_nonjournal_parts=11,
            original_journal_revisions=1,
            restored_journal_revisions=len(rows),
        )
    def native(path, expected_rows, *, excel_factory):
        assert excel_factory == "FICTIONAL_NATIVE"
        assert path in (snapshot, failed, candidate)
        assert expected_rows == (rows[:1] if path == snapshot else rows)
        label = "prepared" if path == snapshot else (
            "failed" if path == failed else "candidate"
        )
        actions.append(f"independent_{label}_native_reopen")
        return "16.0"
    monkeypatch.setattr(recovery, "_read_journal", journal)
    monkeypatch.setattr(recovery, "build_rollback_candidate", build)
    monkeypatch.setattr(recovery, "audit_restored_business_state_before_rollback", audit)
    monkeypatch.setattr(recovery, "verify_native_excel_readonly", native)
    return actions


def test_recovery_candidate_is_built_and_independently_reopened(tmp_path, monkeypatch):
    snapshot, failed, candidate, digest = _files(tmp_path)
    actions = _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest)
    result = recovery.prepare_verified_recovery_candidate(
        snapshot, failed, candidate, expected_snapshot_sha256=digest,
        excel_factory="FICTIONAL_NATIVE",
    )
    assert actions == [
        "read_prepared", "read_failed",
        "independent_prepared_native_reopen", "independent_failed_native_reopen",
        "build_candidate", "audit_candidate", "independent_candidate_native_reopen",
    ]
    assert result.snapshot_sha256 == digest
    assert result.verified_nonjournal_parts == 11
    assert result.journal_revisions == 2
    assert result.operation_id == "FICTIONAL"
    assert result.service_date == "2026-12-18"
    assert result.failed_revision == 1
    assert not hasattr(result, "rollback_verified")
    assert snapshot.read_bytes() == b"FICTIONAL_SNAPSHOT_BYTES"
    assert failed.read_bytes() == b"FICTIONAL_FAILED_BYTES"
    assert candidate.read_bytes() == b"FICTIONAL_RESTORED_CANDIDATE"


@pytest.mark.parametrize("collision", ["snapshot", "failed", "existing"])
def test_recovery_rejects_all_output_collisions_before_any_write(
    tmp_path, monkeypatch, collision,
):
    snapshot, failed, candidate, digest = _files(tmp_path)
    if collision == "snapshot":
        candidate = snapshot
    elif collision == "failed":
        candidate = failed
    else:
        candidate.write_bytes(b"KEEP_EXISTING")
    monkeypatch.setattr(recovery, "build_rollback_candidate",
                        lambda *a, **k: pytest.fail("Unsafe writer launched"))
    with pytest.raises(recovery.RecoveryCoordinatorError):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
        )
    if collision == "existing":
        assert candidate.read_bytes() == b"KEEP_EXISTING"


def test_recovery_does_not_build_when_snapshot_hash_differs(tmp_path, monkeypatch):
    snapshot, failed, candidate, digest = _files(tmp_path)
    snapshot.write_bytes(b"TAMPERED")
    monkeypatch.setattr(recovery, "build_rollback_candidate",
                        lambda *a, **k: pytest.fail("Unsafe writer launched"))
    with pytest.raises(recovery.RecoveryCoordinatorError, match="Snapshot changed"):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
        )
    assert not candidate.exists()


def test_recovery_preserves_candidate_and_refuses_rollback_claim_if_native_fails(
    tmp_path, monkeypatch,
):
    snapshot, failed, candidate, digest = _files(tmp_path)
    actions = _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest)
    original_native = recovery.verify_native_excel_readonly
    def failed_native(path, expected_rows, *, excel_factory):
        if path != candidate:
            return original_native(
                path, expected_rows, excel_factory=excel_factory,
            )
        actions.append("independent_candidate_native_reopen")
        raise RuntimeError("PRIVATE PATIENT IDENTIFIER")
    monkeypatch.setattr(recovery, "verify_native_excel_readonly", failed_native)
    with pytest.raises(recovery.RecoveryCoordinatorError) as caught:
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
            excel_factory="FICTIONAL_NATIVE",
        )
    assert "PRIVATE PATIENT IDENTIFIER" not in str(caught.value)
    assert candidate.read_bytes() == b"FICTIONAL_RESTORED_CANDIDATE"
    assert actions[-1] == "independent_candidate_native_reopen"


def test_recovery_rejects_missing_excel_version_as_unverified(tmp_path, monkeypatch):
    snapshot, failed, candidate, digest = _files(tmp_path)
    _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest)
    original_native = recovery.verify_native_excel_readonly
    monkeypatch.setattr(
        recovery, "verify_native_excel_readonly",
        lambda path, rows, *, excel_factory: (
            None if path == candidate else original_native(
                path, rows, excel_factory=excel_factory,
            )
        ),
    )
    with pytest.raises(recovery.RecoveryCoordinatorError, match="differs"):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
            excel_factory="FICTIONAL_NATIVE",
        )
    assert candidate.exists()


def test_recovery_rejects_dangling_output_symlink_before_writer(tmp_path, monkeypatch):
    snapshot, failed, candidate, digest = _files(tmp_path)
    target = tmp_path / "redirected-unknown.xlsm"
    try:
        candidate.symlink_to(target)
    except (OSError, NotImplementedError):
        pytest.skip("Symlink creation unavailable")
    monkeypatch.setattr(
        recovery, "build_rollback_candidate",
        lambda *a, **k: pytest.fail("Unsafe redirected write"),
    )
    with pytest.raises(recovery.RecoveryCoordinatorError, match="Symlink"):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
        )
    assert candidate.is_symlink()
    assert not target.exists()


def test_macrofree_recovery_requires_explicit_isolated_fictional_directory(
    tmp_path, monkeypatch,
):
    snapshot, failed, candidate, digest = _files(tmp_path)
    monkeypatch.setattr(
        recovery, "build_rollback_candidate",
        lambda *a, **k: pytest.fail("Unsafe macro-free builder started"),
    )
    with pytest.raises(recovery.RecoveryCoordinatorError, match="fictional"):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate,
            expected_snapshot_sha256=digest, require_vba=False,
        )
    assert not candidate.exists()


def test_macrofree_recovery_passes_explicit_mode_only_for_fictional_files(
    tmp_path, monkeypatch,
):
    folder = tmp_path / "DIOMIL_SYNTHETIC_ROLLBACK_123"
    folder.mkdir()
    snapshot = folder / "fictional-prepared.xlsm"
    failed = folder / "fictional-failed.xlsm"
    candidate = folder / "fictional-recovery.xlsm"
    snapshot.write_bytes(b"FICTIONAL_SNAPSHOT_BYTES")
    failed.write_bytes(b"FICTIONAL_FAILED_BYTES")
    digest = sha256(snapshot.read_bytes()).hexdigest()
    actions = _enable_fake_backends(
        monkeypatch, snapshot, failed, candidate, digest,
    )
    original_build = recovery.build_rollback_candidate
    original_audit = recovery.audit_restored_business_state_before_rollback
    def build(*args, **kwargs):
        assert kwargs.pop("require_vba") is False
        return original_build(*args, **kwargs)
    def audit(*args, **kwargs):
        assert kwargs.pop("require_vba") is False
        return original_audit(*args, **kwargs)
    monkeypatch.setattr(recovery, "build_rollback_candidate", build)
    monkeypatch.setattr(
        recovery, "audit_restored_business_state_before_rollback", audit,
    )
    result = recovery.prepare_verified_recovery_candidate(
        snapshot, failed, candidate, expected_snapshot_sha256=digest,
        excel_factory="FICTIONAL_NATIVE", require_vba=False,
    )
    assert result.verified_nonjournal_parts == 11
    assert actions == [
        "read_prepared", "read_failed",
        "independent_prepared_native_reopen", "independent_failed_native_reopen",
        "build_candidate", "audit_candidate", "independent_candidate_native_reopen",
    ]


@pytest.mark.parametrize("rejected_source", ["prepared", "failed"])
def test_failed_source_native_reopen_blocks_candidate_before_build(
    tmp_path, monkeypatch, rejected_source,
):
    snapshot, failed, candidate, digest = _files(tmp_path)
    actions = _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest)
    original_native = recovery.verify_native_excel_readonly

    def reject_source(path, rows, *, excel_factory):
        if path == (snapshot if rejected_source == "prepared" else failed):
            actions.append("rejected_source_native_reopen")
            raise RuntimeError("PRIVATE SOURCE DETAIL")
        return original_native(path, rows, excel_factory=excel_factory)

    monkeypatch.setattr(recovery, "verify_native_excel_readonly", reject_source)
    with pytest.raises(recovery.RecoveryCoordinatorError) as caught:
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
            excel_factory="FICTIONAL_NATIVE",
        )
    assert "PRIVATE SOURCE DETAIL" not in str(caught.value)
    assert "build_candidate" not in actions
    assert not candidate.exists()
    assert snapshot.read_bytes() == b"FICTIONAL_SNAPSHOT_BYTES"
    assert failed.read_bytes() == b"FICTIONAL_FAILED_BYTES"


def test_failed_source_history_must_contain_exact_prepared_prefix(
    tmp_path, monkeypatch,
):
    snapshot, failed, candidate, digest = _files(tmp_path)
    _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest)
    original_journal = recovery._read_journal

    def tampered_journal(path):
        actual = original_journal(path)
        if path == failed:
            first = ("DIFFERENT_OPERATION", *actual[0][1:])
            return (first, *actual[1:])
        return actual

    monkeypatch.setattr(recovery, "_read_journal", tampered_journal)
    monkeypatch.setattr(
        recovery, "build_rollback_candidate",
        lambda *a, **k: pytest.fail("Unsafe candidate builder executed"),
    )
    with pytest.raises(recovery.RecoveryCoordinatorError, match="prefix"):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
            excel_factory="FICTIONAL_NATIVE",
        )
    assert not candidate.exists()


def test_source_native_readback_must_not_mutate_source_bytes(
    tmp_path, monkeypatch,
):
    snapshot, failed, candidate, digest = _files(tmp_path)
    _enable_fake_backends(monkeypatch, snapshot, failed, candidate, digest)
    original_native = recovery.verify_native_excel_readonly

    def mutate_failed(path, rows, *, excel_factory):
        result = original_native(path, rows, excel_factory=excel_factory)
        if path == failed:
            failed.write_bytes(b"CHANGED_AFTER_READONLY_VERIFIER")
        return result

    monkeypatch.setattr(recovery, "verify_native_excel_readonly", mutate_failed)
    monkeypatch.setattr(
        recovery, "build_rollback_candidate",
        lambda *a, **k: pytest.fail("Unsafe candidate builder executed"),
    )
    with pytest.raises(recovery.RecoveryCoordinatorError, match="readback"):
        recovery.prepare_verified_recovery_candidate(
            snapshot, failed, candidate, expected_snapshot_sha256=digest,
            excel_factory="FICTIONAL_NATIVE",
        )
    assert not candidate.exists()
