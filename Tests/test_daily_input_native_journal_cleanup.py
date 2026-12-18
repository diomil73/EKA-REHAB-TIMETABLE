"""Independent Journal readback must never report success after Excel cleanup fails."""

import pytest

from tools import verify_daily_input_journal_prepared as native


class FakeJournal:
    Visible = 2
    ProtectContents = True


class FakeWorkbook:
    ReadOnly = True

    def __init__(self, *, close_error=False):
        self.close_error = close_error
        self.closed = False

    def Worksheets(self, name):
        assert name == "DAILY_INPUT_JOURNAL"
        return FakeJournal()

    def Close(self, SaveChanges):
        assert SaveChanges is False
        self.closed = True
        if self.close_error:
            raise RuntimeError("PRIVATE CLOSE ERROR")


class FakeExcel:
    Version = "16.0"

    def __init__(self, *, close_error=False, quit_error=False):
        self.book = FakeWorkbook(close_error=close_error)
        self.Workbooks = self
        self.quit_error = quit_error
        self.quit_called = False

    def Open(self, filename, **kwargs):
        assert kwargs["ReadOnly"] is True
        assert kwargs["UpdateLinks"] == 0
        assert self.AutomationSecurity == 3
        assert self.EnableEvents is False
        return self.book

    def Quit(self):
        self.quit_called = True
        if self.quit_error:
            raise RuntimeError("PRIVATE QUIT ERROR")


@pytest.mark.parametrize("close_error,quit_error", [
    (False, False), (True, False), (False, True), (True, True),
])
def test_native_readback_requires_successful_excel_close_and_quit(
    monkeypatch, tmp_path, close_error, quit_error,
):
    expected = (("FICTIONAL", 0, "PREPARED", "a" * 64, "b" * 64),)
    app = FakeExcel(close_error=close_error, quit_error=quit_error)
    monkeypatch.setattr(native, "read_native_journal_rows", lambda ws: expected)
    path = tmp_path / "synthetic-only.xlsx"
    path.write_bytes(b"UNTOUCHED")
    if close_error or quit_error:
        with pytest.raises(native.PreparedJournalReadbackError, match="cleanup"):
            native.verify_native_excel_readonly(
                path, expected, excel_factory=lambda: app,
            )
    else:
        assert native.verify_native_excel_readonly(
            path, expected, excel_factory=lambda: app,
        ) == "16.0"
    assert app.book.closed and app.quit_called
    assert path.read_bytes() == b"UNTOUCHED"


def test_native_readback_rejects_mismatch_and_still_closes_excel(monkeypatch, tmp_path):
    app = FakeExcel()
    monkeypatch.setattr(native, "read_native_journal_rows", lambda ws: ())
    with pytest.raises(native.PreparedJournalReadbackError, match="differ"):
        native.verify_native_excel_readonly(
            tmp_path / "fictional.xlsx", (("FICTIONAL",),), excel_factory=lambda: app,
        )
    assert app.book.closed and app.quit_called
