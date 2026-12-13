from __future__ import annotations

from types import SimpleNamespace

import pytest

from rehab_excel.daily_restore_sheet_adapters import (
    DailyChangeLedgerRestoreAdapter,
    DailyReplacementFactsRestoreAdapter,
    RestoreAdapterPreflightError,
)
from rehab_excel.daily_replacement_facts import HEADERS as FACT_HEADERS
from rehab_excel.daily_change_ledger_in_place_vba import HEADERS as MODERN_LEDGER_HEADERS
from tools.restore_daily_replacement_fact import LEGACY_DAILY_CHANGE_LEDGER_HEADERS


class FakeCell:
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col

    @property
    def Column(self):
        return self.col

    def End(self, direction):
        if direction != -4159 or self.row != 1:
            raise AssertionError("Unexpected fake Range.End direction")
        last = max(
            (col for (row, col), value in self.sheet.data.items()
             if row == 1 and value not in (None, "")),
            default=1,
        )
        return FakeCell(self.sheet, 1, last)

    @property
    def Value2(self):
        return self.sheet.data.get((self.row, self.col))

    @Value2.setter
    def Value2(self, value):
        self.sheet.data[(self.row, self.col)] = value

    @property
    def HasFormula(self):
        value = self.Value2
        return isinstance(value, str) and value.startswith("=")


class FakeSheet:
    def __init__(self, name, rows, *, visible=0, protected=False):
        self.Name = name
        self.data = {}
        self.Visible = visible
        self.ProtectContents = protected
        for row, values in enumerate(rows, start=1):
            for col, value in enumerate(values, start=1):
                self.data[(row, col)] = value
        self.UsedRange = SimpleNamespace(Row=1, Rows=SimpleNamespace(Count=max(1, len(rows))))
        self.Rows = SimpleNamespace(Count=100)
        self.Columns = SimpleNamespace(Count=20)

    def Cells(self, row, col):
        return FakeCell(self, row, col)


class FakeWorkbook:
    def __init__(self, sheets, marker="MODERN_A_L"):
        self.sheets = {sheet.Name: sheet for sheet in sheets}
        self.Name = "FICTIONAL.xlsm"
        self.Application = SimpleNamespace(Run=lambda _: marker)

    def Worksheets(self, name):
        return self.sheets[name]


def _facts_pair():
    source_rows = [list(FACT_HEADERS), ["RID-1", "SID-1", "PID-1", "OLD", "NEW", "2026-12-13", "08:00", "reason", "THERAPIST", "RESTORED"]]
    target_rows = [list(FACT_HEADERS), ["RID-1", "SID-1", "PID-1", "OLD", "NEW", "2026-12-13", "08:00", "reason", "THERAPIST", "ACTIVE"]]
    return FakeWorkbook([FakeSheet("DAILY_REPLACEMENT_FACTS", source_rows, visible=2)]), FakeWorkbook([FakeSheet("DAILY_REPLACEMENT_FACTS", target_rows, visible=2)])


def test_facts_adapter_only_commits_status_and_restores_visibility_on_rollback():
    source, target = _facts_pair()
    adapter = DailyReplacementFactsRestoreAdapter(source, target, ("RID-1",))
    adapter.preflight()
    snapshot = adapter.snapshot_owned_state()
    adapter.commit_owned_state()
    adapter.verify_committed_state()
    sheet = target.sheets["DAILY_REPLACEMENT_FACTS"]
    assert sheet.Cells(2, 10).Value2 == "RESTORED"
    assert sheet.Visible == 2
    adapter.restore_snapshot(snapshot)
    adapter.verify_restored_snapshot(snapshot)
    assert sheet.Cells(2, 10).Value2 == "ACTIVE"


def test_facts_adapter_rejects_identity_mismatch_before_snapshot_or_write():
    source, target = _facts_pair()
    target.sheets["DAILY_REPLACEMENT_FACTS"].Cells(2, 3).Value2 = "OTHER"
    adapter = DailyReplacementFactsRestoreAdapter(source, target, ("RID-1",))
    with pytest.raises(RestoreAdapterPreflightError, match="identity/content mismatch"):
        adapter.preflight()
    assert target.sheets["DAILY_REPLACEMENT_FACTS"].Cells(2, 10).Value2 == "ACTIVE"


def _ledger_pair(schema, *, legacy=False, target_marker=None):
    source_headers = list(schema)
    target_headers = list(schema)
    width = len(schema)
    source_row = [None] * width
    target_row = [None] * width
    source_row[0] = target_row[0] = "CID-1"
    status_col, restored_col, display_col = ((12, 17, 19) if legacy else (10, 11, 12))
    source_row[status_col - 1] = "RESTORED"
    source_row[restored_col - 1] = "2026-12-13T13:00:00"
    source_row[display_col - 1] = target_row[display_col - 1] = 77
    target_row[status_col - 1] = "ACTIVE"
    target_row[restored_col - 1] = None
    source = FakeWorkbook([FakeSheet("DAILY_CHANGE_LEDGER", [source_headers, source_row])], marker="LEGACY_A_S" if legacy else "MODERN_A_L")
    target = FakeWorkbook([FakeSheet("DAILY_CHANGE_LEDGER", [target_headers, target_row])], marker=target_marker or ("LEGACY_A_S" if legacy else "MODERN_A_L"))
    return source, target, status_col, restored_col, display_col


@pytest.mark.parametrize(
    ("schema", "legacy"),
    [(MODERN_LEDGER_HEADERS, False), (LEGACY_DAILY_CHANGE_LEDGER_HEADERS, True)],
)
def test_ledger_adapter_maps_owned_columns_and_preserves_display_row(schema, legacy):
    source, target, status_col, restored_col, display_col = _ledger_pair(schema, legacy=legacy)
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    adapter.preflight()
    snapshot = adapter.snapshot_owned_state()
    adapter.commit_owned_state()
    adapter.verify_committed_state()
    sheet = target.sheets["DAILY_CHANGE_LEDGER"]
    assert sheet.Cells(2, status_col).Value2 == "RESTORED"
    assert sheet.Cells(2, restored_col).Value2 == "2026-12-13T13:00:00"
    assert sheet.Cells(2, display_col).Value2 == 77
    adapter.restore_snapshot(snapshot)
    adapter.verify_restored_snapshot(snapshot)
    assert sheet.Cells(2, status_col).Value2 == "ACTIVE"


def test_ledger_adapter_rejects_renderer_marker_mismatch_before_write():
    source, target, *_ = _ledger_pair(MODERN_LEDGER_HEADERS, target_marker="LEGACY_A_S")
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    with pytest.raises(RestoreAdapterPreflightError, match="marker mismatch"):
        adapter.preflight()
    assert target.sheets["DAILY_CHANGE_LEDGER"].Cells(2, 10).Value2 == "ACTIVE"


def test_ledger_adapter_rejects_mixed_schema_before_write():
    source, target, *_ = _ledger_pair(MODERN_LEDGER_HEADERS)
    target.sheets["DAILY_CHANGE_LEDGER"].Cells(1, 12).Value2 = "WRONG"
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    with pytest.raises(RestoreAdapterPreflightError):
        adapter.preflight()
    assert target.sheets["DAILY_CHANGE_LEDGER"].Cells(2, 10).Value2 == "ACTIVE"


def test_ledger_adapter_rejects_preview_target_row_presence_mismatch():
    source, target, *_ = _ledger_pair(MODERN_LEDGER_HEADERS)
    del source.sheets["DAILY_CHANGE_LEDGER"].data[(2, 1)]
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    with pytest.raises(RestoreAdapterPreflightError, match="row presence differs"):
        adapter.preflight()
    assert target.sheets["DAILY_CHANGE_LEDGER"].Cells(2, 10).Value2 == "ACTIVE"
