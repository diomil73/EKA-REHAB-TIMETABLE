"""Fictional, COM-injected patient report binding audit safety tests."""
from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
import pytest

from tools import audit_private_v5_patient_history_controls_readonly as d


class Shapes:
    def __init__(self, values):
        self.values = values

    def __call__(self, name):
        return self.values[name]


def fictional_sheet(workbook_name="Synthetic.xlsm"):
    return SimpleNamespace(Shapes=Shapes({
        "ekaPatientHistory_" + suffix: SimpleNamespace(
            OnAction="'" + workbook_name + "'!" + macro, Visible=-1,
        )
        for suffix, macro in d.CONTROLS
    }))


def test_six_expected_controls_match_approved_patient_history_vba():
    from rehab_excel.patient_history_report_vba import PATIENT_REPORT_VBA
    assert len(d.CONTROLS) == 6
    for suffix, macro in d.CONTROLS:
        assert 'EnsurePatientButton ws, "' + suffix + '"' in PATIENT_REPORT_VBA
        assert '"' + macro + '"' in PATIENT_REPORT_VBA
    assert all(d.inspect_controls(fictional_sheet(), "Synthetic.xlsm").values())


def test_onaction_rejects_external_workbook_and_wrong_macros():
    assert d.binding_matches("[0]!ShowPatientHistoryDaily", "ShowPatientHistoryDaily", "A.xlsm")
    assert d.binding_matches("'A.xlsm'!ShowPatientHistoryDaily", "ShowPatientHistoryDaily", "A.xlsm")
    assert not d.binding_matches("'Other.xlsm'!ShowPatientHistoryDaily",
                                 "ShowPatientHistoryDaily", "A.xlsm")
    assert not d.binding_matches("OtherMacro", "ShowPatientHistoryDaily", "A.xlsm")
    assert not d.binding_matches("'A.xlsm'!OtherMacro", "ShowPatientHistoryDaily", "A.xlsm")


def test_hidden_or_missing_patient_controls_fail_closed():
    sheet = fictional_sheet()
    sheet.Shapes.values["ekaPatientHistory_Daily"].Visible = 0
    assert d.inspect_controls(sheet, "Synthetic.xlsm")["Daily"] is False
    sheet.Shapes.values.pop("ekaPatientHistory_Monthly")
    assert d.inspect_controls(sheet, "Synthetic.xlsm")["Monthly"] is False


def test_rejects_wrong_private_candidate_hash_before_native_excel(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    xlsm = root / "Synthetic.xlsm"
    xlsm.write_bytes(b"synthetic-only")
    with pytest.raises(d.NavigationSafetyStop, match="ledger_candidate_hash_mismatch"):
        d.audit(xlsm, root, excel_factory=lambda: (_ for _ in ()).throw(
            AssertionError("Must not open Excel for unverified workbook")
        ))


def test_com_injected_readonly_inspection_has_no_save_or_macro_call(tmp_path, monkeypatch, capsys):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    xlsm = root / "Synthetic.xlsm"
    xlsm.write_bytes(b"fictional")
    monkeypatch.setattr(d, "validate_private_candidate", lambda source, private_root: xlsm)
    calls = []

    class Book:
        ReadOnly = True
        Name = "Synthetic.xlsm"

        def Worksheets(self, name):
            assert name == d.SHEET
            return fictional_sheet()

        def Close(self, **kwargs):
            calls.append(("close", kwargs))

    class Excel:
        def __init__(self):
            self.Workbooks = self
            self.AutomationSecurity = None
        def Open(self, path, **kwargs):
            assert self.AutomationSecurity == 3
            assert kwargs["ReadOnly"] is True
            assert kwargs["UpdateLinks"] == 0
            return Book()
        def Quit(self):
            calls.append(("quit", None))

    assert d.audit(xlsm, root, excel_factory=Excel) == 0
    assert calls == [("close", {"SaveChanges": False}), ("quit", None)]
    assert "V5_PATIENT_HISTORY_CONTROLS=GREEN" in capsys.readouterr().out
    assert xlsm.read_bytes() == b"fictional"


def test_rejected_non_readonly_open_never_approves(tmp_path, monkeypatch):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    xlsm = root / "Synthetic.xlsm"
    xlsm.write_bytes(b"fictional")
    monkeypatch.setattr(d, "validate_private_candidate", lambda source, private_root: xlsm)

    class Book:
        ReadOnly = False
        def Close(self, **kwargs):
            assert kwargs == {"SaveChanges": False}

    class Excel:
        def __init__(self):
            self.Workbooks = self
        def Open(self, path, **kwargs):
            assert kwargs["ReadOnly"] is True
            return Book()
        def Quit(self):
            pass

    with pytest.raises(d.NavigationSafetyStop, match="workbook_not_readonly"):
        d.audit(xlsm, root, excel_factory=Excel)
