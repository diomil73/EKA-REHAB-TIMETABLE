"""Fictional session-to-Excel-surface mapping; no workbooks or macros."""
from __future__ import annotations

import pytest

from rehab_core.application_access_policy import AccessRole
from rehab_core.pin_credential_primitives import enroll_pin
from rehab_core.pin_session_prototype import PinSessionPrototype, SessionDenied
from rehab_core.session_request_gate_prototype import SessionRequestGate
from rehab_core.workbook_session_surface_gate import WorkbookSessionSurfaceGate
from rehab_core.workbook_access_surfaces import (
    MACRO_READ_RESOURCES, SHEET_READ_RESOURCES,
)


def setup():
    now = [100.0]
    sessions = PinSessionPrototype({
        AccessRole.PHYSIOTHERAPIST: enroll_pin(AccessRole.PHYSIOTHERAPIST, "1234"),
        AccessRole.SUPERUSER: enroll_pin(AccessRole.SUPERUSER, "fictional superuser"),
        AccessRole.ADMINISTRATOR_OBSERVER: enroll_pin(
            AccessRole.ADMINISTRATOR_OBSERVER, "fictional administrator"
        ),
    }, clock=lambda: now[0])
    gate = WorkbookSessionSurfaceGate(SessionRequestGate(sessions))
    return sessions, gate, now


def test_observer_may_see_and_print_common_master_only():
    sessions, gate, _ = setup()
    token = sessions.login(AccessRole.OBSERVER, "")
    assert gate.may_view_sheet(token, "MASTER_SCHEDULE")
    assert gate.may_invoke_read_macro(token, "GoToMaster")
    assert gate.may_print_common_master(token, "MASTER_SCHEDULE")
    assert not gate.may_view_sheet(token, "PATIENT_HISTORY_REPORT")
    assert not gate.may_invoke_read_macro(token, "OpenPatientHistoryReport")
    assert not gate.may_print_common_master(token, "PATIENT_HISTORY_REPORT")


def test_physiotherapy_can_reach_daily_and_replacement_but_not_statistics():
    sessions, gate, _ = setup()
    token = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert gate.may_view_sheet(token, "THERAPIST_DAILY")
    assert gate.may_view_sheet(token, "REPLACEMENTS")
    assert gate.may_invoke_read_macro(token, "ToolbarTherapistDaily")
    assert not gate.may_view_sheet(token, "DAILY_INPUT")
    assert not gate.may_invoke_read_macro(token, "ToolbarAbsences")
    assert not gate.may_invoke_read_macro(token, "OpenTherapistHistoryReport")


def test_administrator_observer_has_no_statistics_or_writes_by_read_macro():
    sessions, gate, _ = setup()
    token = sessions.login(AccessRole.OBSERVER, "fictional administrator")
    assert gate.may_view_sheet(token, "MASTER_SCHEDULE")
    assert not gate.may_view_sheet(token, "PATIENT_HISTORY_REPORT")
    assert not gate.may_invoke_read_macro(token, "ShowSelectedPatientChart")
    assert not gate.may_invoke_read_macro(token, "ExportManagementOnlyWorkbook")
    assert gate.may_print_common_master(token, "MASTER_SCHEDULE")


def test_superuser_allowed_only_registered_known_read_macros_not_unknown_writers():
    sessions, gate, _ = setup()
    token = sessions.login(AccessRole.SUPERUSER, "fictional superuser")
    assert all(gate.may_view_sheet(token, name) for name in SHEET_READ_RESOURCES)
    from rehab_core.workbook_session_surface_gate import NON_READ_ONLY_MACROS
    assert all(
        gate.may_invoke_read_macro(token, name)
        for name in MACRO_READ_RESOURCES
        if name not in NON_READ_ONLY_MACROS
    )
    assert all(
        not gate.may_invoke_read_macro(token, name)
        for name in NON_READ_ONLY_MACROS
    )
    assert not gate.may_invoke_read_macro(token, "ExportManagementOnlyWorkbook")
    assert not gate.may_invoke_read_macro(token, "ApplyDailyInputPreview")
    assert not gate.may_invoke_read_macro(token, "UnreviewedMacro")
    assert not gate.may_view_sheet(token, "UNREVIEWED_SHEET")
    assert gate.may_print_common_master(token, "MASTER_SCHEDULE")


def test_forged_and_qualified_macro_names_never_authorize():
    sessions, gate, _ = setup()
    token = sessions.login(AccessRole.SUPERUSER, "fictional superuser")
    for value in ("'Other.xlsm'!GoToMaster", "[0]!GoToMaster",
                  " GoToMaster", "gotomaster", "GoToMaster ", "", None):
        assert not gate.may_invoke_read_macro(token, value)
    for value in ("master_schedule", "MASTER_SCHEDULE ", "", None):
        assert not gate.may_view_sheet(token, value)


def test_failed_switch_ttl_and_workstation_lock_revoke_read_and_print():
    sessions, gate, now = setup()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert gate.may_invoke_read_macro(old, "ToolbarTherapistDaily")
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.SUPERUSER, "wrong")
    assert not gate.may_invoke_read_macro(old, "ToolbarTherapistDaily")
    next_token = sessions.login(AccessRole.OBSERVER, "")
    now[0] += 300
    assert not gate.may_print_common_master(next_token, "MASTER_SCHEDULE")
    last = sessions.login(AccessRole.OBSERVER, "")
    sessions.workstation_locked()
    assert not gate.may_view_sheet(last, "MASTER_SCHEDULE")


def test_pin_rotation_revokes_previous_macro_access():
    sessions, gate, _ = setup()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert gate.may_view_sheet(old, "THERAPIST_DAILY")
    assert sessions.rotate_specialty(
        AccessRole.PHYSIOTHERAPIST,
        old_pin="fictional superuser",
        new_pin="4321", confirmation="4321",
    )
    assert not gate.may_view_sheet(old, "THERAPIST_DAILY")
    fresh = sessions.login(AccessRole.PHYSIOTHERAPIST, "4321")
    assert gate.may_view_sheet(fresh, "THERAPIST_DAILY")


def test_rejects_untrusted_request_gate():
    with pytest.raises(TypeError):
        WorkbookSessionSurfaceGate(None)
    with pytest.raises(TypeError):
        WorkbookSessionSurfaceGate(object())


def test_effectful_management_export_is_never_an_ordinary_read_permission():
    from rehab_excel.therapist_history_report_vba import THERAPIST_HISTORY_MODULE_CODE
    from rehab_core.workbook_session_surface_gate import NON_READ_ONLY_MACROS

    assert "ExportManagementOnlyWorkbook" in NON_READ_ONLY_MACROS
    export_code = THERAPIST_HISTORY_MODULE_CODE.split(
        "Public Sub ExportManagementOnlyWorkbook()", 1
    )[1].split("End Sub", 1)[0]
    assert "ThisWorkbook.Save" in export_code
    assert 'CreateObject("WScript.Shell").Run' in export_code

    sessions, gate, _ = setup()
    superuser = sessions.login(AccessRole.SUPERUSER, "fictional superuser")
    assert not gate.may_invoke_read_macro(
        superuser, "ExportManagementOnlyWorkbook"
    )
    observer = sessions.login(AccessRole.OBSERVER, "")
    assert not gate.may_invoke_read_macro(
        observer, "ExportManagementOnlyWorkbook"
    )


def test_all_known_report_render_chart_export_macros_are_effectful_not_read():
    from rehab_core.workbook_session_surface_gate import NON_READ_ONLY_MACROS
    from rehab_excel.patient_history_report_vba import PATIENT_REPORT_VBA
    from rehab_excel.therapist_history_report_vba import THERAPIST_HISTORY_MODULE_CODE

    assert {
        "OpenPatientHistoryReport",
        "ShowPatientHistoryDaily",
        "ShowPatientHistoryOverall",
        "ShowSelectedPatientChart",
        "OpenTherapistHistoryReport",
        "ShowTherapistHistoryToday",
        "ShowSelectedTherapistChart",
        "HighlightSelectedTherapistRow",
        "OpenManagementSummary",
        "ShowManagementSummaryDaily",
        "ExportManagementOnlyWorkbook",
    } <= NON_READ_ONLY_MACROS
    assert "RenderPatientHistory" in PATIENT_REPORT_VBA
    assert "ws.Unprotect" in PATIENT_REPORT_VBA
    assert "RenderTherapistHistoryReport" in THERAPIST_HISTORY_MODULE_CODE
    assert "ws.Unprotect" in THERAPIST_HISTORY_MODULE_CODE
    assert NON_READ_ONLY_MACROS <= MACRO_READ_RESOURCES.keys()

    sessions, gate, _ = setup()
    superuser = sessions.login(AccessRole.SUPERUSER, "fictional superuser")
    for macro in NON_READ_ONLY_MACROS:
        assert not gate.may_invoke_read_macro(superuser, macro)
