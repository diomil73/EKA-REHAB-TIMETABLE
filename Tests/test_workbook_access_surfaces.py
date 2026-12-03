import re

from rehab_core.application_access_policy import AccessRole
from rehab_core.workbook_access_surfaces import (
    MACRO_READ_RESOURCES,
    SHEET_READ_RESOURCES,
    can_invoke_read_macro,
    can_view_workbook_sheet,
)


def test_all_roles_can_view_master_and_only_master_print_is_in_base_policy():
    for role in AccessRole:
        assert can_view_workbook_sheet(role, "MASTER_SCHEDULE")


def test_physio_can_view_daily_therapist_and_replacement_surface():
    role = AccessRole.PHYSIOTHERAPIST
    assert can_view_workbook_sheet(role, "THERAPIST_DAILY")
    assert can_view_workbook_sheet(role, "REPLACEMENTS")
    assert not can_view_workbook_sheet(role, "DAILY_INPUT")


def test_non_superusers_cannot_view_statistics_or_management_sheets():
    protected_sheets = (
        "PATIENT_HISTORY_REPORT",
        "THERAPIST_HISTORY_REPORT",
        "MANAGEMENT_SUMMARY",
    )
    for role in AccessRole:
        if role is AccessRole.SUPERUSER:
            continue
        for sheet in protected_sheets:
            assert not can_view_workbook_sheet(role, sheet)


def test_admin_observer_progress_entitlement_does_not_imply_patient_statistics():
    role = AccessRole.ADMINISTRATOR_OBSERVER
    assert not can_view_workbook_sheet(role, "PATIENT_HISTORY_REPORT")
    assert not can_view_workbook_sheet(role, "THERAPIST_HISTORY_REPORT")


def test_all_public_patient_and_therapist_report_macros_are_registered():
    from rehab_excel.patient_history_report_vba import PATIENT_REPORT_VBA
    from rehab_excel.therapist_history_report_vba import (
        THERAPIST_HISTORY_MODULE_CODE,
    )

    patient_public = set(
        re.findall(r"^Public Sub ([A-Za-z0-9_]+)", PATIENT_REPORT_VBA, re.MULTILINE)
    )
    therapist_public = set(
        re.findall(
            r"^Public Sub ([A-Za-z0-9_]+)",
            THERAPIST_HISTORY_MODULE_CODE,
            re.MULTILINE,
        )
    )
    assert patient_public
    assert therapist_public
    assert patient_public <= MACRO_READ_RESOURCES.keys()
    assert therapist_public <= MACRO_READ_RESOURCES.keys()


def test_physio_cannot_invoke_patient_or_therapist_statistics_macros_directly():
    role = AccessRole.PHYSIOTHERAPIST
    for macro in (
        "OpenPatientHistoryReport",
        "ShowPatientHistoryDaily",
        "ShowSelectedPatientChart",
        "OpenTherapistHistoryReport",
        "ShowTherapistHistoryToday",
        "OpenManagementSummary",
        "ExportManagementOnlyWorkbook",
    ):
        assert not can_invoke_read_macro(role, macro)


def test_only_superuser_can_invoke_management_and_statistics_macros():
    for role in AccessRole:
        expected = role is AccessRole.SUPERUSER
        for macro in (
            "OpenPatientHistoryReport",
            "OpenTherapistHistoryReport",
            "OpenManagementSummary",
            "ExportManagementOnlyWorkbook",
        ):
            assert can_invoke_read_macro(role, macro) is expected


def test_physio_can_invoke_daily_therapist_navigation_but_not_unknown_macros():
    role = AccessRole.PHYSIOTHERAPIST
    assert can_invoke_read_macro(role, "ToolbarTherapistDaily")
    assert not can_invoke_read_macro(role, "UnregisteredReportMacro")


def test_unknown_sheets_and_macros_fail_closed_for_non_superusers():
    for role in AccessRole:
        if role is AccessRole.SUPERUSER:
            continue
        assert not can_view_workbook_sheet(role, "FUTURE_UNKNOWN_SHEET")
        assert not can_invoke_read_macro(role, "FutureUnknownMacro")


def test_superuser_can_view_all_current_and_future_sheet_surfaces():
    role = AccessRole.SUPERUSER
    assert all(can_view_workbook_sheet(role, sheet) for sheet in SHEET_READ_RESOURCES)
    assert can_view_workbook_sheet(role, "FUTURE_UNKNOWN_SHEET")
    assert can_invoke_read_macro(role, "FutureUnknownMacro")


def test_empty_surface_identifiers_fail_closed():
    assert not can_view_workbook_sheet(AccessRole.SUPERUSER, "")
    assert not can_invoke_read_macro(AccessRole.SUPERUSER, "")
