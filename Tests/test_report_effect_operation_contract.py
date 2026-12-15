"""Synthetic classification tests: never open, invoke, save or export."""
from __future__ import annotations

from dataclasses import FrozenInstanceError
import pytest

from rehab_core.application_access_policy import ReadResource
from rehab_core.report_effect_operation_contract import (
    ReportEffect, REPORT_OPERATIONS, effectful_report_execution_enabled,
    inspect_report_operation,
)
from rehab_core.workbook_access_surfaces import MACRO_READ_RESOURCES
from rehab_core.workbook_session_surface_gate import NON_READ_ONLY_MACROS


def test_exact_effectful_macro_inventory_has_no_unclassified_name():
    assert set(REPORT_OPERATIONS) == NON_READ_ONLY_MACROS
    assert len(REPORT_OPERATIONS) == len(NON_READ_ONLY_MACROS)
    for name, operation in REPORT_OPERATIONS.items():
        assert operation.macro == name
        assert operation.scope is MACRO_READ_RESOURCES[name]
        assert type(operation.effect) is ReportEffect
        assert operation.executable is False


@pytest.mark.parametrize("name,effect,scope", [
    ("OpenPatientHistoryReport", ReportEffect.RENDER, ReadResource.PATIENT_STATISTICS),
    ("ShowPatientHistoryWeekly", ReportEffect.RENDER, ReadResource.PATIENT_STATISTICS),
    ("ShowSelectedPatientChart", ReportEffect.CHART, ReadResource.PATIENT_STATISTICS),
    ("OpenTherapistHistoryReport", ReportEffect.RENDER, ReadResource.THERAPIST_STATISTICS),
    ("ShowTherapistHistoryCurrentYear", ReportEffect.RENDER, ReadResource.THERAPIST_STATISTICS),
    ("ShowSelectedTherapistChart", ReportEffect.CHART, ReadResource.THERAPIST_STATISTICS),
    ("HighlightSelectedTherapistRow", ReportEffect.SELECTION, ReadResource.THERAPIST_STATISTICS),
    ("OpenManagementSummary", ReportEffect.RENDER, ReadResource.MANAGEMENT_SUMMARY),
    ("ShowManagementSummaryOverall", ReportEffect.RENDER, ReadResource.MANAGEMENT_SUMMARY),
    ("ExportManagementOnlyWorkbook", ReportEffect.EXPORT, ReadResource.THERAPIST_STATISTICS),
])
def test_known_effects_are_correctly_classified_but_never_enabled(name, effect, scope):
    info = inspect_report_operation(name)
    assert info is not None
    assert info.effect is effect
    assert info.scope is scope
    assert info.executable is False
    assert not effectful_report_execution_enabled(name)


def test_unknown_or_qualified_macro_is_not_an_authorized_operation():
    for name in (
        "UnlistedMacro", "GoToMaster", "ExitApplication",
        "ApplyDailyInputPreview",
        "'Other.xlsm'!ExportManagementOnlyWorkbook",
        "[0]!OpenPatientHistoryReport", "", None, 123,
    ):
        assert inspect_report_operation(name) is None
        assert not effectful_report_execution_enabled(name)


def test_report_operation_is_immutable_and_does_not_confer_execution():
    info = inspect_report_operation("ExportManagementOnlyWorkbook")
    assert info is not None
    with pytest.raises(FrozenInstanceError):
        info.executable = True
    assert not effectful_report_execution_enabled("ExportManagementOnlyWorkbook")


def test_export_and_chart_effects_are_source_anchored():
    from rehab_excel.therapist_history_report_vba import THERAPIST_HISTORY_MODULE_CODE
    from rehab_excel.patient_history_report_vba import PATIENT_REPORT_VBA

    export = THERAPIST_HISTORY_MODULE_CODE.split(
        "Public Sub ExportManagementOnlyWorkbook()", 1
    )[1].split("End Sub", 1)[0]
    assert "ThisWorkbook.Save" in export
    assert "WScript.Shell" in export
    assert "ws.Unprotect" in PATIENT_REPORT_VBA
    assert "ws.Unprotect" in THERAPIST_HISTORY_MODULE_CODE
    assert "RenderPatientHistory" in PATIENT_REPORT_VBA
    assert "RenderTherapistHistoryReport" in THERAPIST_HISTORY_MODULE_CODE
