from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import sys

from rehab_excel.daily_change_ledger_in_place_vba import VBA_CODE as APPROVED_LEDGER_VBA_CODE
from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba
from rehab_excel.vba_source_equivalence import equivalent_vba_readback
from rehab_excel.daily_input_journal import JOURNAL_HEADERS, JOURNAL_SHEET
from rehab_excel.daily_input_journal_vba import (
    JOURNAL_MODULE_CODE, JOURNAL_MODULE_NAME,
)


REQUIRED_APP_COMPONENTS: tuple[str, ...] = (
    "modApplicationShell",
    "modMasterToolbar",
    "modRegistrationMenu",
    "frmRegistrationMenu",
    "frmNewPatient",
    "frmNewTherapist",
    "frmNewStudent",
    "modPatientRegistrationBridge",
    "frmEditPatient",
    "modDailyInputAction",
    "modDailyInputJournal",
    "modGlobalReplacementAction",
    "modReplacementOperator",
    "frmReplacementDecision",
    "modTherapistWorkloadStrip",
    "modDailyChangeLedger",
    "modOutpatientSchedule",
    "frmOutpatientSchedule",
    "modOutpatientInSession",
    "modSchedulingConflict",
    "frmSchedulingConflict",
    "modOutpatientScheduleEdit",
    "modOutpatientScheduleManager",
    "frmOutpatientScheduleManager",
    "modCloseDayAction",
)

REQUIRED_APP_SHEETS: tuple[str, ...] = (
    "OUTPATIENT_SCHEDULE",
    "DAILY_CHANGE_LEDGER",
)

OUTPATIENT_SCHEDULE_HEADERS: tuple[str, ...] = (
    "PatientID",
    "Ασθενής",
    "Θεραπεία",
    "Ώρα",
    "Ημέρες",
    "Θεραπευτής",
)

DAILY_CHANGE_LEDGER_HEADERS: tuple[str, ...] = (
    "ChangeID",
    "Date",
    "ChangeType",
    "SubjectID",
    "Subject",
    "FromText",
    "ToText",
    "Reason",
    "SourceRow",
    "Status",
    "RestoredAt",
    "DisplayRow",
)


class ApplicationContractError(RuntimeError):
    pass


@dataclass(frozen=True)
class ApplicationContractReport:
    workbook_path: str
    component_names: tuple[str, ...]
    required_components: tuple[str, ...]


def _headers(workbook, sheet_name: str, expected: tuple[str, ...]) -> tuple[str, ...]:
    sheet = workbook.Worksheets(sheet_name)
    return tuple(
        str(sheet.Cells(1, index).Value or "").strip()
        for index in range(1, len(expected) + 1)
    )


def _canonical_vba_source(value: str) -> str:
    return value.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


def _assert_ledger_module_identity(vbproject) -> None:
    """Refuse an embedded ledger implementation unlike the approved source."""
    try:
        component = vbproject.VBComponents.Item("modDailyChangeLedger")
        module = component.CodeModule
        count = int(module.CountOfLines)
        actual = str(module.Lines(1, count)) if count else ""
    except Exception as exc:
        # COM exception messages may contain private source or local paths.
        raise ApplicationContractError("Could not verify embedded ledger VBA identity") from None
    # Both canonical installation pathways are reviewed. The private
    # integrated demo installs the in-session Restore-guard variant; older
    # isolated previews may legitimately contain the pre-bridge base module.
    # No arbitrary case-insensitive match or unknown third variant is allowed.
    approved_variants = (
        APPROVED_LEDGER_VBA_CODE,
        build_in_session_modern_ledger_vba(APPROVED_LEDGER_VBA_CODE),
    )
    if not any(equivalent_vba_readback(expected, actual)
               for expected in approved_variants):
        raise ApplicationContractError("Embedded DAILY_CHANGE_LEDGER VBA source identity mismatch")


def _assert_journal_module_identity(vbproject) -> None:
    """Reject missing, empty, modified or stubbed Daily Input Journal VBA."""
    try:
        component = vbproject.VBComponents.Item(JOURNAL_MODULE_NAME)
        if int(component.Type) != 1:  # vbext_ct_StdModule
            raise ApplicationContractError("Journal VBA component is not a standard module")
        module = component.CodeModule
        count = int(module.CountOfLines)
        actual = str(module.Lines(1, count)) if count else ""
    except ApplicationContractError:
        raise
    except Exception:
        # COM exception data may reveal private paths/source; fail closed.
        raise ApplicationContractError(
            "Could not verify embedded Journal VBA identity"
        ) from None
    if not equivalent_vba_readback(JOURNAL_MODULE_CODE, actual):
        raise ApplicationContractError(
            "Embedded DAILY_INPUT_JOURNAL VBA source identity mismatch"
        )


def _assert_journal_sheet_contract(workbook) -> None:
    """Require the actual append-only worksheet, not merely a named VBA stub."""
    try:
        sheet = workbook.Worksheets(JOURNAL_SHEET)
        visible = int(sheet.Visible)
        protected = bool(sheet.ProtectContents)
        headers = tuple(
            sheet.Cells(1, column).Value2
            for column in range(1, len(JOURNAL_HEADERS) + 1)
        )
        formula_header = any(
            bool(sheet.Cells(1, column).HasFormula)
            for column in range(1, len(JOURNAL_HEADERS) + 1)
        )
    except Exception:
        raise ApplicationContractError(
            "Could not verify protected DAILY_INPUT_JOURNAL worksheet"
        ) from None
    if visible != 2 or not protected or formula_header or headers != JOURNAL_HEADERS:
        raise ApplicationContractError(
            "DAILY_INPUT_JOURNAL worksheet protection/visibility/schema mismatch"
        )


def assert_application_contract(workbook_path: str | Path) -> ApplicationContractReport:
    """Require the workbook to contain the established canonical application stack."""

    path = Path(workbook_path).resolve()
    if not path.exists():
        raise ApplicationContractError(f"Workbook not found: {path}")
    if path.suffix.casefold() != ".xlsm":
        raise ApplicationContractError("Application contract requires an .xlsm workbook")
    if sys.platform != "win32":
        raise ApplicationContractError(
            "Application contract verification requires Windows + Microsoft Excel"
        )

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise ApplicationContractError("pywin32 is required") from exc

    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        # No VBA/Auto_Open code may execute during a read-only contract inspection.
        excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        workbook = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)

        if not bool(workbook.HasVBProject):
            raise ApplicationContractError("Workbook has no VBA project")

        try:
            vbproject = workbook.VBProject
            component_names = tuple(
                sorted(
                    str(vbproject.VBComponents.Item(index).Name)
                    for index in range(1, int(vbproject.VBComponents.Count) + 1)
                )
            )
        except Exception as exc:
            raise ApplicationContractError(
                "Could not inspect VBA components. Enable Trust access to the VBA project object model."
            ) from exc

        missing = tuple(name for name in REQUIRED_APP_COMPONENTS if name not in set(component_names))
        if missing:
            raise ApplicationContractError(
                "Workbook is not a complete application artifact; missing VBA component(s): "
                + ", ".join(missing)
            )

        _assert_ledger_module_identity(vbproject)
        _assert_journal_module_identity(vbproject)
        _assert_journal_sheet_contract(workbook)

        sheet_names = {
            str(workbook.Worksheets.Item(index).Name)
            for index in range(1, int(workbook.Worksheets.Count) + 1)
        }
        missing_sheets = tuple(name for name in REQUIRED_APP_SHEETS if name not in sheet_names)
        if missing_sheets:
            raise ApplicationContractError(
                "Workbook is not a complete application artifact; missing required sheet(s): "
                + ", ".join(missing_sheets)
            )

        if _headers(workbook, "OUTPATIENT_SCHEDULE", OUTPATIENT_SCHEDULE_HEADERS) != OUTPATIENT_SCHEDULE_HEADERS:
            raise ApplicationContractError(
                "Workbook is not a complete application artifact; OUTPATIENT_SCHEDULE header schema is invalid"
            )

        if _headers(workbook, "DAILY_CHANGE_LEDGER", DAILY_CHANGE_LEDGER_HEADERS) != DAILY_CHANGE_LEDGER_HEADERS:
            raise ApplicationContractError(
                "Workbook is not a complete application artifact; DAILY_CHANGE_LEDGER header schema is invalid"
            )

        return ApplicationContractReport(
            workbook_path=str(path),
            component_names=component_names,
            required_components=REQUIRED_APP_COMPONENTS,
        )
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
