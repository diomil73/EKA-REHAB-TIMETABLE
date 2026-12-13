from __future__ import annotations

import inspect

import pytest

from Python.tools.restore_daily_replacement_fact import (
    AuthoritativeDailyRestoreError,
    LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
    LEGACY_DAILY_CHANGE_LEDGER_SCHEMA,
    MODERN_DAILY_CHANGE_LEDGER_SCHEMA,
    _validate_legacy_daily_change_ledger_headers,
    classify_daily_change_ledger_headers,
    _mark_ledger_restored,
)
from Python.rehab_excel.daily_change_ledger_in_place_vba import (
    HEADERS as MODERN_DAILY_CHANGE_LEDGER_HEADERS,
)
from Python.tools.restore_daily_replacement_facts import _RestoreOutputBackend


def test_exact_modern_a_to_l_schema_is_accepted_with_owned_columns():
    schema = classify_daily_change_ledger_headers(MODERN_DAILY_CHANGE_LEDGER_HEADERS)
    assert schema == MODERN_DAILY_CHANGE_LEDGER_SCHEMA
    assert (schema.status_column, schema.restored_at_column, schema.display_row_column) == (10, 11, 12)


def test_exact_legacy_a_to_s_schema_is_accepted_with_owned_columns():
    schema = classify_daily_change_ledger_headers(LEGACY_DAILY_CHANGE_LEDGER_HEADERS)
    assert schema == LEGACY_DAILY_CHANGE_LEDGER_SCHEMA
    assert (schema.status_column, schema.restored_at_column, schema.display_row_column) == (12, 17, 19)
    _validate_legacy_daily_change_ledger_headers(LEGACY_DAILY_CHANGE_LEDGER_HEADERS)


def test_modern_schema_allows_only_trailing_empty_cells():
    schema = classify_daily_change_ledger_headers((*MODERN_DAILY_CHANGE_LEDGER_HEADERS, None, "", "  "))
    assert schema == MODERN_DAILY_CHANGE_LEDGER_SCHEMA


@pytest.mark.parametrize(
    "headers",
    [
        MODERN_DAILY_CHANGE_LEDGER_HEADERS[:11],
        tuple("Unexpected" if index == 9 else value
              for index, value in enumerate(MODERN_DAILY_CHANGE_LEDGER_HEADERS)),
        (*MODERN_DAILY_CHANGE_LEDGER_HEADERS, "UnexpectedExtraHeader"),
        LEGACY_DAILY_CHANGE_LEDGER_HEADERS[:18],
        tuple("Unexpected" if index == 11 else value
              for index, value in enumerate(LEGACY_DAILY_CHANGE_LEDGER_HEADERS)),
        (),
    ],
)
def test_mixed_malformed_or_unknown_ledger_schema_fails_closed(headers):
    with pytest.raises(AuthoritativeDailyRestoreError, match="expected exact modern A:L or legacy A:S"):
        classify_daily_change_ledger_headers(headers)


def test_legacy_only_compatibility_guard_still_rejects_modern_schema():
    with pytest.raises(AuthoritativeDailyRestoreError, match="expected legacy A:S"):
        _validate_legacy_daily_change_ledger_headers(MODERN_DAILY_CHANGE_LEDGER_HEADERS)


def test_single_restore_preflights_schema_before_schema_mapped_writes():
    source = inspect.getsource(_mark_ledger_restored)
    guard = source.index("classify_daily_change_ledger_headers(actual_headers)")
    status_write = source.index("ledger_schema.status_column")
    timestamp_write = source.index("ledger_schema.restored_at_column")
    assert guard < status_write
    assert guard < timestamp_write
    assert "ws.Columns.Count" in source


def test_bulk_restore_preflights_schema_before_any_projection_or_ledger_write():
    guard_source = inspect.getsource(_RestoreOutputBackend._validate_ledger_schema)
    assert "classify_daily_change_ledger_headers(actual_headers)" in guard_source

    apply_source = inspect.getsource(_RestoreOutputBackend.apply)
    assert apply_source.index("self._validate_ledger_schema(workbook)") < apply_source.index(
        "self._apply_master_projection(workbook)"
    )

    mark_source = inspect.getsource(_RestoreOutputBackend._mark_ledger_rows)
    assert "self.ledger_schema.status_column" in mark_source
    assert "self.ledger_schema.restored_at_column" in mark_source
    assert "schema was not preflighted" in mark_source
