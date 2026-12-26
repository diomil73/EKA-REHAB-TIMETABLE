"""Source-derived workbook sheet and report-macro access registry.

This is a static authorization map, not an authentication/session provider.
It must be called only after a trusted composition root verifies the session.
Unknown non-Superuser surfaces fail closed.
"""
from __future__ import annotations

from rehab_core.application_access_policy import (
    AccessRole,
    ReadResource,
    can_view_resource,
)


# Exact sheet identifiers found in current workbook/VBA source.
SHEET_READ_RESOURCES: dict[str, ReadResource] = {
    "MASTER_SCHEDULE": ReadResource.MASTER,
    "THERAPIST_DAILY": ReadResource.DAILY_THERAPIST,
    "PT_DAILY": ReadResource.DAILY_THERAPIST,  # R06B and R07
    "REPLACEMENTS": ReadResource.THERAPY_REPLACEMENT,
    "PATIENT_HISTORY_REPORT": ReadResource.PATIENT_STATISTICS,
    "THERAPIST_HISTORY_REPORT": ReadResource.THERAPIST_STATISTICS,
    "MANAGEMENT_SUMMARY": ReadResource.MANAGEMENT_SUMMARY,
    # DAILY_INPUT is a user-facing sheet, but operator visibility was not
    # established for non-Superuser roles. It is intentionally restricted.
    "DAILY_INPUT": ReadResource.DAILY_INPUT,
}


# Direct public VBA entry points, not merely their visible shape buttons.
# Every listed report macro must be protected at the macro boundary as well
# as by hiding/omitting the corresponding navigation button.
MACRO_READ_RESOURCES: dict[str, ReadResource] = {
    "GoToMaster": ReadResource.MASTER,
    "ToolbarTherapistDaily": ReadResource.DAILY_THERAPIST,
    "ToolbarAbsences": ReadResource.DAILY_INPUT,
    "ToolbarRegistryManagement": ReadResource.REGISTRY_MANAGEMENT,
    "OpenPatientHistoryReport": ReadResource.PATIENT_STATISTICS,
    "ShowPatientHistoryDaily": ReadResource.PATIENT_STATISTICS,
    "ShowPatientHistoryWeekly": ReadResource.PATIENT_STATISTICS,
    "ShowPatientHistoryMonthly": ReadResource.PATIENT_STATISTICS,
    "ShowPatientHistoryOverall": ReadResource.PATIENT_STATISTICS,
    "ShowSelectedPatientChart": ReadResource.PATIENT_STATISTICS,
    "OpenTherapistHistoryReport": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryToday": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryYesterday": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryCurrentWeek": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryCurrentMonth": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryCurrentYear": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryDaily": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryWeekly": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryMonthly": ReadResource.THERAPIST_STATISTICS,
    "ShowTherapistHistoryOverall": ReadResource.THERAPIST_STATISTICS,
    "OpenManagementSummary": ReadResource.MANAGEMENT_SUMMARY,
    "ShowManagementSummaryDaily": ReadResource.MANAGEMENT_SUMMARY,
    "ShowManagementSummaryWeekly": ReadResource.MANAGEMENT_SUMMARY,
    "ShowManagementSummaryMonthly": ReadResource.MANAGEMENT_SUMMARY,
    "ShowManagementSummaryOverall": ReadResource.MANAGEMENT_SUMMARY,
    "ShowSelectedTherapistChart": ReadResource.THERAPIST_STATISTICS,
    "HighlightSelectedTherapistRow": ReadResource.THERAPIST_STATISTICS,
    "ExportManagementOnlyWorkbook": ReadResource.THERAPIST_STATISTICS,
}


def can_view_workbook_sheet(role: AccessRole, sheet_name: str) -> bool:
    """Check a known sheet name; unknown sheets are denied to non-Superusers."""
    if not isinstance(sheet_name, str) or not sheet_name.strip():
        return False
    if role is AccessRole.SUPERUSER:
        return True
    resource = SHEET_READ_RESOURCES.get(sheet_name.strip().upper())
    return resource is not None and can_view_resource(role, resource)


def can_invoke_read_macro(role: AccessRole, macro_name: str) -> bool:
    """Check a public navigation/report macro at its direct invocation boundary."""
    if not isinstance(macro_name, str) or not macro_name.strip():
        return False
    if role is AccessRole.SUPERUSER:
        return True
    resource = MACRO_READ_RESOURCES.get(macro_name.strip())
    return resource is not None and can_view_resource(role, resource)
