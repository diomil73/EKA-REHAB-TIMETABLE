"""Fictional orchestration test: per-phase Save/Close/reopen boundaries."""
from types import SimpleNamespace

import pytest

from tools import diagnose_daily_input_journal_revisions_native as harness


@pytest.mark.parametrize(
    "pending_decision,fictional_failure",
    [(False, False), (True, False), (False, True)],
)
def test_synthetic_journal_checks_each_durable_revision(
    monkeypatch, tmp_path, pending_decision, fictional_failure,
):
    saved = {"rows": (), "save_count": 0}
    apps = []

    class FakeBook:
        ReadOnly = False

        def __init__(self):
            self.rows = saved["rows"]
            self.Worksheets = lambda name: self

        def SaveAs(self, filename, FileFormat):
            assert FileFormat == 51
            from pathlib import Path
            Path(filename).write_bytes(b"synthetic-only")
            saved["rows"] = self.rows

        def Save(self):
            saved["save_count"] += 1
            saved["rows"] = self.rows

        def Close(self, SaveChanges):
            assert SaveChanges is False

    class FakeApp:
        def __init__(self):
            self.book = FakeBook()
            self.Workbooks = SimpleNamespace(
                Add=lambda: self.book,
                Open=self.open_writable,
            )
            self.quit_calls = 0

        def open_writable(self, filename, **kwargs):
            assert kwargs["ReadOnly"] is False
            self.book = FakeBook()
            return self.book

        def Quit(self):
            self.quit_calls += 1

    def factory():
        app = FakeApp()
        apps.append(app)
        return app

    def stage(book, operation, *, expected_prior_rows):
        assert book.rows == expected_prior_rows
        assert operation.revision == len(book.rows)
        book.rows += (operation,)
        return True

    seen = []

    def independent_verify(path, expected, operation, f):
        assert f is factory
        assert expected == saved["rows"]
        assert expected[-1] == operation
        seen.append((operation.phase.value, saved["save_count"]))

    monkeypatch.setattr(harness, "ensure_daily_input_journal_sheet",
                        lambda book, save_after_create: None)
    monkeypatch.setattr(harness, "stage_native_operation_revision_with_prefix", stage)
    monkeypatch.setattr(harness, "read_native_journal_rows", lambda ws: ws.rows)
    monkeypatch.setattr(harness, "_verify_independently", independent_verify)

    output = tmp_path / "synthetic.xlsx"
    result = harness.run_disposable_native_journal_check(
        output, excel_factory=factory, pending_decision=pending_decision,
        fictional_failure=fictional_failure,
    )
    expected_phases = ("PREPARED", "INPUT_AND_LEDGER_COMMITTED")
    if fictional_failure:
        expected_phases += ("FAILED",)
    else:
        expected_phases += ("PROJECTIONS_VERIFIED",)
        if pending_decision:
            expected_phases += ("PENDING_OPERATOR_DECISION",)
        expected_phases += ("REPLACEMENTS_RESOLVED",)
    assert result == expected_phases
    assert [count for _, count in seen] == list(range(1, len(expected_phases) + 1))
    assert len(apps) == len(expected_phases)
    assert all(app.quit_calls == 1 for app in apps)
    assert output.read_bytes() == b"synthetic-only"


def test_fictional_failure_mode_cannot_overlap_pending_mode(tmp_path):
    with pytest.raises(harness.SyntheticNativeJournalError, match="cannot overlap"):
        harness.run_disposable_native_journal_check(
            tmp_path / "overlap.xlsx", pending_decision=True,
            fictional_failure=True, excel_factory=lambda: pytest.fail("Excel started"),
        )
    assert not (tmp_path / "overlap.xlsx").exists()
