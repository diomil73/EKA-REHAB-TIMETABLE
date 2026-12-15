"""Fictional workbook stand-ins; never launch Excel or touch private V5."""
from pathlib import Path
from unittest.mock import Mock

import pytest

from tools import inspect_private_v5_patient_entry_wiring_readonly as tool


FORM = 'Private Sub cmdSave_Click()\npatientId = RegisterPatientInWorkbook(\nOpenPatientScheduling patientId\nEnd Sub'
BRIDGE = 'Public Function RegisterPatientInWorkbook(\nThisWorkbook.Save\nRefreshPlannerRow\nRebuildMasterFast'
SCHED = 'Private Sub cmdSaveProgram_Click()\nSavePatientProgramAtomic\nEnd Sub'
RUNTIME = 'Public Sub OpenPatientScheduling(ByVal patientId As String)'


def complete():
    return {
        tool.FORM_NAME: (3, FORM),
        tool.BRIDGE_NAME: (1, BRIDGE),
        tool.SCHEDULE_FORM: (3, SCHED),
        tool.SCHEDULE_RUNTIME: (1, RUNTIME),
        tool.MASTER_RUNTIME: (1, "Option Explicit"),
    }


def test_full_path_source_markers_present_does_not_authorize_execution():
    status = tool.classify_patient_path(complete())
    assert status == {
        "PATIENT_FORM": "PRESENT",
        "PATIENT_REGISTRATION": "WIRED_SOURCE_ONLY",
        "PATIENT_SCHEDULING": "WIRED_SOURCE_ONLY",
        "REGISTRATION_BRIDGE": "PRESENT_EFFECTFUL",
        "REGISTRATION_TO_SCHEDULING": "PRESENT",
        "SCHEDULING_FORM_COMPONENT": "SAVE_HANDLER_PRESENT",
        "SCHEDULING_RUNTIME_COMPONENT": "ENTRYPOINT_PRESENT",
        "MASTER_RENDER_COMPONENT": "PRESENT",
    }


def test_base_preview_only_never_mistaken_for_committed_registration():
    c = complete()
    c[tool.FORM_NAME] = (3, 'Τα στοιχεία είναι έτοιμα για αποστολή')
    status = tool.classify_patient_path(c)
    assert status["PATIENT_REGISTRATION"] == "PREVIEW_ONLY"
    assert status["PATIENT_SCHEDULING"] == "NOT_WIRED"


def test_missing_or_unrecognized_bridge_fails_classification():
    c = complete()
    del c[tool.BRIDGE_NAME]
    assert tool.classify_patient_path(c)["REGISTRATION_BRIDGE"] == "MISSING"
    c[tool.BRIDGE_NAME] = (1, "Public Function RegisterPatientInWorkbook(")
    assert tool.classify_patient_path(c)["REGISTRATION_BRIDGE"] == "UNRECOGNIZED"
    c[tool.BRIDGE_NAME] = (3, BRIDGE)
    assert tool.classify_patient_path(c)["REGISTRATION_BRIDGE"] == "WRONG_COMPONENT_TYPE"


def test_missing_scheduling_runtime_is_not_ready():
    c = complete()
    del c[tool.SCHEDULE_RUNTIME]
    assert tool.classify_patient_path(c)["PATIENT_SCHEDULING"] == "NOT_WIRED"


class Component:
    def __init__(self, name, kind, source):
        self.Name = name
        self.Type = kind
        self.CodeModule = Mock()
        self.CodeModule.CountOfLines = 1
        self.CodeModule.Lines.return_value = source


class Components:
    def __init__(self, items):
        self.items = items
        self.Count = len(items)
    def Item(self, i):
        return self.items[i - 1]


def test_inspector_only_reports_fixed_flags_and_never_opens_writable(monkeypatch):
    path = Path("/fictional/DIOMIL_PRIVATE/source.xlsm")
    monkeypatch.setattr(tool, "validate_private_candidate", lambda a,b: path)
    monkeypatch.setattr(tool, "sha", lambda a: "fixed")
    items = [Component(name, kind, src) for name, (kind, src) in complete().items()]
    book = Mock()
    book.ReadOnly = True
    book.VBProject.VBComponents = Components(items)
    app = Mock()
    app.Workbooks.Open.return_value = book
    lines = []
    result = tool.inspect(path, path.parent, excel_factory=lambda: app, output=lines.append)
    assert result == 0
    assert app.Workbooks.Open.call_args.kwargs["ReadOnly"] is True
    assert app.AutomationSecurity == 3
    assert app.EnableEvents is False
    book.Close.assert_called_once_with(SaveChanges=False)
    app.Quit.assert_called_once()
    assert "INTEGRATED_SOURCE_MARKERS=PRESENT" in lines
    assert "PATIENTS_REGISTERED=NO" in lines
    assert "WORKBOOK_SAVED=NO" in lines


def test_readonly_inspector_rejects_preview_only_without_saving(monkeypatch):
    path = Path("/fictional/DIOMIL_PRIVATE/source.xlsm")
    monkeypatch.setattr(tool, "validate_private_candidate", lambda a,b: path)
    monkeypatch.setattr(tool, "sha", lambda a: "fixed")
    c = complete()
    c[tool.FORM_NAME] = (3, 'Τα στοιχεία είναι έτοιμα για αποστολή')
    items = [Component(name, kind, src) for name, (kind, src) in c.items()]
    book = Mock(ReadOnly=True)
    book.VBProject.VBComponents = Components(items)
    app = Mock()
    app.Workbooks.Open.return_value = book
    lines = []
    assert tool.inspect(path, path.parent, excel_factory=lambda: app, output=lines.append) == 3
    assert "PATIENT_REGISTRATION=PREVIEW_ONLY" in lines
    book.Close.assert_called_once_with(SaveChanges=False)


def test_wrong_candidate_hash_stops_before_excel_creation(monkeypatch):
    monkeypatch.setattr(tool, "validate_private_candidate", lambda a,b: (_ for _ in ()).throw(
        tool.NavigationSafetyStop("ledger_candidate_hash_mismatch")
    ))
    used = []
    with pytest.raises(tool.NavigationSafetyStop):
        tool.inspect(Path("bad.xlsm"), Path("root"), excel_factory=lambda: used.append(1))
    assert not used


def test_exact_missing_scheduling_link_is_reported_without_patient_data():
    c = complete()
    c[tool.FORM_NAME] = (3, FORM.replace("OpenPatientScheduling patientId", ""))
    s = tool.classify_patient_path(c)
    assert s["PATIENT_REGISTRATION"] == "WIRED_SOURCE_ONLY"
    assert s["REGISTRATION_TO_SCHEDULING"] == "MISSING"
    assert s["PATIENT_SCHEDULING"] == "NOT_WIRED"

def test_missing_scheduling_component_is_distinguished_from_missing_handler():
    c = complete()
    del c[tool.SCHEDULE_FORM]
    assert tool.classify_patient_path(c)["SCHEDULING_FORM_COMPONENT"] == "MISSING"
    c[tool.SCHEDULE_FORM] = (3, "Private Sub cmdSaveProgram_Click()\nEnd Sub")
    s = tool.classify_patient_path(c)
    assert s["SCHEDULING_FORM_COMPONENT"] == "SAVE_HANDLER_MISSING"
    assert s["PATIENT_SCHEDULING"] == "NOT_WIRED"
