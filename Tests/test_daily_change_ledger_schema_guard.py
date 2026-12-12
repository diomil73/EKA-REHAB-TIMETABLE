from __future__ import annotations

import inspect

import pytest

from Python.tools.restore_daily_replacement_fact import (
    AuthoritativeDailyRestoreError,
    LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
    _validate_legacy_daily_change_ledger_headers,
    _mark_ledger_restored,
)
from Python.tools.restore_daily_replacement_facts import _RestoreOutputBackend


def test_exact_legacy_a_to_s_schema_is_accepted():
    _validate_legacy_daily_change_ledger_headers(LEGACY_DAILY_CHANGE_LEDGER_HEADERS)


@pytest.mark.parametrize(
    "headers",
    [
        LEGACY_DAILY_CHANGE_LEDGER_HEADERS[:12],
        ("ChangeID", "Date", "PatientID", "Patient", "OriginalProvider",
         "OriginalTime", "EffectiveProvider", "EffectiveTime", "Reason",
         "OriginalCell", "EffectiveCell", "Status", "RestoredAt"),
        tuple("Unexpected" if index == 11 else value
              for index, value in enumerate(LEGACY_DAILY_CHANGE_LEDGER_HEADERS)),
        (),
    ],
)
def test_modern_or_unknown_ledger_schema_fails_closed(headers):
    with pytest.raises(AuthoritativeDailyRestoreError, match="expected legacy A:S"):
        _validate_legacy_daily_change_ledger_headers(headers)


def test_single_restore_preflights_schema_before_status_or_timestamp_writes():
    source = inspect.getsource(_mark_ledger_restored)
    guard = source.index("_validate_legacy_daily_change_ledger_headers(actual_headers)")
    status_write = source.index("ws.Cells(row, 12).Value = STATUS_RESTORED")
    timestamp_write = source.index("ws.Cells(row, 17).Value = datetime.now()")
    assert guard < status_write
    assert guard < timestamp_write


def test_bulk_restore_uses_same_shared_schema_guard():
    source = inspect.getsource(_RestoreOutputBackend._validate_ledger_schema)
    assert "_validate_legacy_daily_change_ledger_headers(actual_headers)" in source
