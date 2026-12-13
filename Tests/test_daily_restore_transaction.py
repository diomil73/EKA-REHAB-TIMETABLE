from __future__ import annotations

from dataclasses import dataclass

import pytest

from rehab_excel.daily_restore_transaction import (
    RESTORE_SHEET_ORDER,
    RestoreTransactionError,
    execute_restore_transaction,
)


@dataclass
class FakeSheet:
    sheet_name: str
    value: str = "before"
    fail_preflight: bool = False
    fail_snapshot: bool = False
    fail_release: bool = False
    fail_finalize: bool = False
    fail_commit: bool = False
    fail_verify: bool = False
    fail_rollback: bool = False
    events: list[str] | None = None

    def _event(self, value):
        if self.events is not None:
            self.events.append(f"{self.sheet_name}:{value}")

    def preflight(self):
        self._event("preflight")
        if self.fail_preflight:
            raise RuntimeError("preflight rejected")

    def snapshot_owned_state(self):
        self._event("snapshot")
        if self.fail_snapshot:
            raise RuntimeError("snapshot failed")
        return self.value

    def release_snapshot(self, snapshot):
        self._event("release")
        if self.fail_release:
            raise RuntimeError("release failed")

    def commit_owned_state(self):
        self._event("commit")
        self.value = "after"
        if self.fail_commit:
            raise RuntimeError("partial commit failure")

    def verify_committed_state(self):
        self._event("verify")
        if self.fail_verify or self.value != "after":
            raise RuntimeError("commit verification failed")

    def restore_snapshot(self, snapshot):
        self._event("rollback")
        self.value = snapshot
        if self.fail_rollback:
            raise RuntimeError("rollback failed")

    def finalize_rollback(self, snapshot):
        self._event("finalize_rollback")
        if self.fail_finalize:
            raise RuntimeError("finalize failed")

    def verify_restored_snapshot(self, snapshot):
        self._event("verify_rollback")
        if self.value != snapshot:
            raise RuntimeError("snapshot mismatch")


def _adapters(**overrides):
    result = {}
    events = []
    for name in RESTORE_SHEET_ORDER:
        result[name] = FakeSheet(name, events=events, **overrides.get(name, {}))
    return result, events


def test_preflights_and_snapshots_all_five_before_first_commit():
    adapters, events = _adapters()
    receipt = execute_restore_transaction(adapters)
    first_commit = next(i for i, event in enumerate(events) if event.endswith(":commit"))
    assert all(events.index(f"{name}:preflight") < first_commit for name in RESTORE_SHEET_ORDER)
    assert all(events.index(f"{name}:snapshot") < first_commit for name in RESTORE_SHEET_ORDER)
    assert receipt.committed_sheets == RESTORE_SHEET_ORDER
    assert receipt.rollback_verified is False
    assert all(item.value == "after" for item in adapters.values())


def test_preflight_failure_performs_no_snapshots_or_writes():
    adapters, events = _adapters(
        THERAPIST_DAILY={"fail_preflight": True}
    )
    with pytest.raises(RuntimeError, match="preflight rejected"):
        execute_restore_transaction(adapters)
    assert not any(event.endswith(":snapshot") for event in events)
    assert not any(event.endswith(":commit") for event in events)
    assert all(item.value == "before" for item in adapters.values())


@pytest.mark.parametrize("failed_name", RESTORE_SHEET_ORDER)
def test_partial_commit_failure_rolls_back_all_five_in_reverse_and_verifies(failed_name):
    adapters, events = _adapters(**{failed_name: {"fail_commit": True}})
    with pytest.raises(RestoreTransactionError, match="rollback verified"):
        execute_restore_transaction(adapters)
    rollback_events = [event for event in events if event.endswith(":rollback")]
    assert rollback_events == [
        f"{name}:rollback" for name in reversed(RESTORE_SHEET_ORDER)
    ]
    assert all(item.value == "before" for item in adapters.values())
    assert all(
        f"{name}:verify_rollback" in events for name in RESTORE_SHEET_ORDER
    )


@pytest.mark.parametrize("failed_name", RESTORE_SHEET_ORDER)
def test_post_commit_verification_failure_rolls_back_all_five(failed_name):
    adapters, _ = _adapters(**{failed_name: {"fail_verify": True}})
    with pytest.raises(RestoreTransactionError, match="rollback verified"):
        execute_restore_transaction(adapters)
    assert all(item.value == "before" for item in adapters.values())


def test_rollback_failure_is_reported_as_unverified_and_never_as_success():
    adapters, _ = _adapters(
        MASTER_SCHEDULE={"fail_commit": True, "fail_rollback": True}
    )
    with pytest.raises(RestoreTransactionError, match="rollback UNVERIFIED"):
        execute_restore_transaction(adapters)


def test_wrong_or_incomplete_sheet_set_is_rejected_before_preflight():
    adapters, events = _adapters()
    adapters.pop("DAILY_STATISTICS")
    with pytest.raises(RestoreTransactionError, match="exact five-sheet order"):
        execute_restore_transaction(adapters)
    assert events == []



def test_success_releases_all_snapshots_only_after_all_commit_verification():
    adapters, events = _adapters()
    receipt = execute_restore_transaction(adapters)
    first_release = next(i for i, event in enumerate(events) if event.endswith(":release"))
    last_verify = max(i for i, event in enumerate(events) if event.endswith(":verify"))
    assert first_release > last_verify
    assert all(f"{name}:release" in events for name in RESTORE_SHEET_ORDER)
    assert receipt.snapshot_cleanup_errors == ()


def test_snapshot_failure_releases_only_snapshots_already_created():
    adapters, events = _adapters(
        THERAPIST_DAILY={"fail_snapshot": True}
    )
    with pytest.raises(RuntimeError, match="snapshot failed"):
        execute_restore_transaction(adapters)
    assert "DAILY_REPLACEMENT_FACTS:release" in events
    assert "DAILY_CHANGE_LEDGER:release" in events
    assert "THERAPIST_DAILY:release" not in events
    assert not any(event.endswith(":commit") for event in events)


def test_success_reports_snapshot_release_failure_without_claiming_rollback():
    adapters, _ = _adapters(
        MASTER_SCHEDULE={"fail_release": True}
    )
    receipt = execute_restore_transaction(adapters)
    assert receipt.committed_sheets == RESTORE_SHEET_ORDER
    assert receipt.rollback_verified is False
    assert receipt.snapshot_cleanup_errors == (
        "MASTER_SCHEDULE: snapshot release failed: release failed",
    )



def test_dependent_projection_finalizes_after_all_sheet_rollbacks_before_verification():
    adapters, events = _adapters(
        THERAPIST_DAILY={"fail_commit": True}
    )
    with pytest.raises(RestoreTransactionError, match="rollback verified"):
        execute_restore_transaction(adapters)
    last_restore = max(i for i, event in enumerate(events) if event.endswith(":rollback"))
    finalize = events.index("THERAPIST_DAILY:finalize_rollback")
    first_verify = min(i for i, event in enumerate(events) if event.endswith(":verify_rollback"))
    assert finalize > last_restore
    assert finalize < first_verify



def test_workbook_save_occurs_after_all_commits_and_before_verification():
    adapters, events = _adapters()
    receipt = execute_restore_transaction(
        adapters,
        save_workbook=lambda: events.append("WORKBOOK:save"),
    )
    save_index = events.index("WORKBOOK:save")
    last_commit = max(i for i, event in enumerate(events) if event.endswith(":commit"))
    first_verify = min(i for i, event in enumerate(events) if event.endswith(":verify"))
    assert last_commit < save_index < first_verify
    assert receipt.snapshot_cleanup_errors == ()


def test_failed_commit_save_triggers_rollback_and_persists_rollback():
    adapters, events = _adapters()
    calls = 0

    def save():
        nonlocal calls
        calls += 1
        events.append(f"WORKBOOK:save:{calls}")
        if calls == 1:
            raise RuntimeError("synthetic commit save failure")

    with pytest.raises(RestoreTransactionError, match="rollback verified"):
        execute_restore_transaction(adapters, save_workbook=save)
    assert calls == 2
    assert "WORKBOOK:save:2" in events
    assert all(f"{name}:verify_rollback" in events for name in RESTORE_SHEET_ORDER)


def test_failed_rollback_save_is_reported_as_unverified():
    adapters, events = _adapters()
    calls = 0

    def save():
        nonlocal calls
        calls += 1
        raise RuntimeError("synthetic save failure")

    with pytest.raises(RestoreTransactionError, match="rollback UNVERIFIED"):
        execute_restore_transaction(adapters, save_workbook=save)
    assert calls == 2
