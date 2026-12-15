"""Read-only inventory of report VBA effects, independent of execution.

All entries are from the existing report VBA modules. Classification is a
static design contract: a session's report-view entitlement is *not* enough
to safely invoke any of these macros. No export or report effect is enabled.
"""
from __future__ import annotations

from dataclasses import dataclass
from enum import Enum

from rehab_core.application_access_policy import ReadResource
from rehab_core.workbook_access_surfaces import MACRO_READ_RESOURCES
from rehab_core.workbook_session_surface_gate import NON_READ_ONLY_MACROS


class ReportEffect(str, Enum):
    RENDER = "render_report_sheet"
    CHART = "mutate_report_chart"
    SELECTION = "mutate_report_selection"
    EXPORT = "save_and_export_file"


@dataclass(frozen=True)
class ReportOperation:
    macro: str
    scope: ReadResource
    effect: ReportEffect
    # Effectful actions do not have a service-side operation gate yet.
    executable: bool = False


_REPORT_RENDER = frozenset({
    "OpenPatientHistoryReport",
    "ShowPatientHistoryDaily", "ShowPatientHistoryWeekly",
    "ShowPatientHistoryMonthly", "ShowPatientHistoryOverall",
    "OpenTherapistHistoryReport",
    "ShowTherapistHistoryToday", "ShowTherapistHistoryYesterday",
    "ShowTherapistHistoryCurrentWeek", "ShowTherapistHistoryCurrentMonth",
    "ShowTherapistHistoryCurrentYear", "ShowTherapistHistoryDaily",
    "ShowTherapistHistoryWeekly", "ShowTherapistHistoryMonthly",
    "ShowTherapistHistoryOverall",
    "OpenManagementSummary", "ShowManagementSummaryDaily",
    "ShowManagementSummaryWeekly", "ShowManagementSummaryMonthly",
    "ShowManagementSummaryOverall",
})
_REPORT_CHART = frozenset({
    "ShowSelectedPatientChart", "ShowSelectedTherapistChart",
})
_REPORT_SELECTION = frozenset({"HighlightSelectedTherapistRow"})
_REPORT_EXPORT = frozenset({"ExportManagementOnlyWorkbook"})

_EFFECT_NAMES = {
    ReportEffect.RENDER: _REPORT_RENDER,
    ReportEffect.CHART: _REPORT_CHART,
    ReportEffect.SELECTION: _REPORT_SELECTION,
    ReportEffect.EXPORT: _REPORT_EXPORT,
}

# Developer error must fail at import, not silently lose a classified macro.
_all = [name for names in _EFFECT_NAMES.values() for name in names]
if len(_all) != len(set(_all)) or set(_all) != NON_READ_ONLY_MACROS:
    raise RuntimeError("report_effect_classification_incomplete_or_ambiguous")

REPORT_OPERATIONS = {
    name: ReportOperation(
        macro=name,
        scope=MACRO_READ_RESOURCES[name],
        effect=effect,
    )
    for effect, names in _EFFECT_NAMES.items()
    for name in names
}


def inspect_report_operation(macro_name: str) -> ReportOperation | None:
    """Return effects metadata, NOT execution authorization."""
    if type(macro_name) is not str:
        return None
    return REPORT_OPERATIONS.get(macro_name)


def effectful_report_execution_enabled(macro_name: str) -> bool:
    """Hard-off until a separately reviewed trusted operation dispatcher.

    The return value deliberately never depends on role, PIN or session:
    neither Superuser nor a client-supplied token can enable VBA effects.
    """
    operation = inspect_report_operation(macro_name)
    return bool(operation and operation.executable)
