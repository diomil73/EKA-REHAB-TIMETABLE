"""Synthetic COM stand-ins only. No private XLSM or Excel process."""
from pathlib import Path
from unittest.mock import Mock

import pytest

from tools import walkthrough_private_v5_readonly_demo as demo


class Sheet:
    def __init__(self, *, raises=False):
        self.raises = raises
        self.activated = 0

    def Activate(self):
        if self.raises:
            raise RuntimeError("no")
        self.activated += 1


class Sheets:
    def __init__(self, *, hidden=False):
        self.map = {
            name: Sheet(raises=hidden and i == 1)
            for i, (_, name) in enumerate(demo.VISIBLE_SHEETS)
        }
    def __call__(self, name):
        return self.map[name]


class Workbook:
    ReadOnly = True
    def __init__(self, *, hidden=False):
        self.Worksheets = Sheets(hidden=hidden)
        self.close_args = []
    def Close(self, **kwargs):
        self.close_args.append(kwargs)


class Application:
    def __init__(self, *, hidden=False):
        self.book = Workbook(hidden=hidden)
        self.Workbooks = Mock()
        self.Workbooks.Open.return_value = self.book
        self.quit_count = 0
    def Quit(self):
        self.quit_count += 1


def run(monkeypatch, *, hidden=False, pause=None):
    private = Path("/fictional/DIOMIL_PRIVATE/source.xlsm")
    monkeypatch.setattr(demo, "validate_private_candidate", lambda a, b: private)
    monkeypatch.setattr(demo, "sha", lambda a: "fixed-digest")
    app = Application(hidden=hidden)
    messages = []
    result = demo.walkthrough(
        private, private.parent, excel_factory=lambda: app,
        pause=pause or (lambda prompt: ""),
        output=messages.append,
    )
    return result, app, messages


def test_readonly_walkthrough_shows_three_preexisting_screens_without_macros(monkeypatch):
    result, app, lines = run(monkeypatch)
    assert result == 0
    assert [app.book.Worksheets.map[name].activated for _, name in demo.VISIBLE_SHEETS] == [1,1,1]
    assert app.Workbooks.Open.call_args.kwargs["ReadOnly"] is True
    assert app.Workbooks.Open.call_args.kwargs["UpdateLinks"] == 0
    assert app.AutomationSecurity == 3
    assert app.EnableEvents is False
    assert app.book.close_args == [{"SaveChanges": False}]
    assert app.quit_count == 1
    assert "SOURCE_HASH_UNCHANGED=YES" in lines
    assert "MACROS_EXECUTED=NO" in lines
    assert "OPERATIONAL_ACCEPTANCE=NO" in lines


def test_hidden_report_stops_without_unhiding_or_saving(monkeypatch):
    result, app, lines = run(monkeypatch, hidden=True)
    assert result == 2
    assert "PATIENT_HISTORY_DISPLAY=UNAVAILABLE" in lines
    assert app.book.close_args == [{"SaveChanges": False}]
    assert app.quit_count == 1
    assert "V5_READONLY_VISUAL_WALKTHROUGH=PARTIAL" in lines


def test_operator_ctrl_c_closes_workbook_without_save(monkeypatch):
    def interrupted(prompt):
        raise KeyboardInterrupt
    result, app, lines = run(monkeypatch, pause=interrupted)
    assert result == 0
    assert app.book.close_args == [{"SaveChanges": False}]
    assert app.quit_count == 1
    assert "WALKTHROUGH_STOPPED_BY_OPERATOR=YES" in lines


def test_invalid_candidate_checked_before_excel_instantiation(monkeypatch):
    monkeypatch.setattr(demo, "validate_private_candidate", lambda a,b: (_ for _ in ()).throw(
        demo.NavigationSafetyStop("ledger_candidate_hash_mismatch")
    ))
    used = []
    with pytest.raises(demo.NavigationSafetyStop):
        demo.walkthrough(Path("bad.xlsm"), Path("root"), excel_factory=lambda: used.append(1))
    assert not used


def test_writable_open_fails_closed_and_closes_without_save(monkeypatch):
    p = Path("/fictional/DIOMIL_PRIVATE/source.xlsm")
    monkeypatch.setattr(demo, "validate_private_candidate", lambda a,b: p)
    monkeypatch.setattr(demo, "sha", lambda a: "digest")
    app = Application()
    app.book.ReadOnly = False
    with pytest.raises(demo.NavigationSafetyStop, match="workbook_not_readonly"):
        demo.walkthrough(p, p.parent, excel_factory=lambda: app)
    assert app.book.close_args == [{"SaveChanges": False}]
    assert app.quit_count == 1
