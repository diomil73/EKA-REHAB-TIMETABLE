"""Session-bound, read-only workbook surface authorization for service design.

NO Excel execution, COM/VBA calls, workbook mutation, client endpoint or IPC.
The future trusted service must authenticate the calling process and own the
session coordinator. This gate intentionally refuses any unknown direct VBA
macro (including for Superuser): an unclassified macro may be a writer.
"""
from __future__ import annotations

from rehab_core.application_access_policy import ReadResource
from rehab_core.session_request_gate_prototype import (
    Request, RequestKind, SessionRequestGate,
)
from rehab_core.workbook_access_surfaces import (
    MACRO_READ_RESOURCES, SHEET_READ_RESOURCES,
)

# Explicit source-reviewed persistent/export side effects. These VBA entry
# points may NOT be approved by a logical read entitlement. In particular,
# ExportManagementOnlyWorkbook calls ThisWorkbook.Save and an external
# process to create another file. A distinct authorized transaction boundary
# with identity, export policy, privacy validation and audit is required.
# These public procedures perform rendering, report-sheet edits, chart
# changes or external export. They need a separately designed, reviewed
# effectful-operation authorization boundary, not a pure read entitlement.
# All known report entry points are closed until that gate exists.
NON_READ_ONLY_MACROS = frozenset(
    name for name in MACRO_READ_RESOURCES
    if name not in {
        "GoToMaster",
        "ToolbarTherapistDaily",
        "ToolbarAbsences",
        "ToolbarRegistryManagement",
    }
)


class WorkbookSessionSurfaceGate:
    """Only registered report/navigation reads and the common Master print."""

    def __init__(self, request_gate: SessionRequestGate) -> None:
        if type(request_gate) is not SessionRequestGate:
            raise TypeError("trusted_session_request_gate_required")
        self.__gate = request_gate

    def may_view_sheet(self, token: str, sheet_name: str) -> bool:
        if type(sheet_name) is not str or not sheet_name:
            return False
        # The registry is conservative, deliberately not the full collection
        # of sensitive workbook internals. No auto-discovery is an entitlement.
        resource = SHEET_READ_RESOURCES.get(sheet_name)
        if type(resource) is not ReadResource:
            return False
        return self.__gate.permits(token, Request(RequestKind.READ, resource))

    def may_invoke_read_macro(self, token: str, macro_name: str) -> bool:
        if type(macro_name) is not str or not macro_name:
            return False
        # No splitting at "!": VBA OnAction qualifiers and workbook ownership
        # belong to a separate native validation boundary.
        # Unknown macros are DENIED even to Superuser: they may write.
        if macro_name in NON_READ_ONLY_MACROS:
            return False
        resource = MACRO_READ_RESOURCES.get(macro_name)
        if type(resource) is not ReadResource:
            return False
        return self.__gate.permits(token, Request(RequestKind.READ, resource))

    def may_print_common_master(self, token: str, sheet_name: str) -> bool:
        if type(sheet_name) is not str or sheet_name != "MASTER_SCHEDULE":
            return False
        return self.__gate.permits(
            token, Request(RequestKind.PRINT, ReadResource.MASTER),
        )
