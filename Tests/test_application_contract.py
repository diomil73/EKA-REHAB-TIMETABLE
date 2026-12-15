from __future__ import annotations

from pathlib import Path
import inspect

from rehab_excel.application_contract import (
    DAILY_CHANGE_LEDGER_HEADERS,
    OUTPATIENT_SCHEDULE_HEADERS,
    REQUIRED_APP_COMPONENTS,
    REQUIRED_APP_SHEETS,
    assert_application_contract,
)
from tools import preview_daily_input_sheet


def test_application_contract_covers_existing_app_ui_stack():
    required = set(REQUIRED_APP_COMPONENTS)
    expected = {
        "modApplicationShell", "modMasterToolbar", "modRegistrationMenu", "frmRegistrationMenu",
        "frmNewPatient", "frmNewTherapist", "frmNewStudent", "modPatientRegistrationBridge",
        "frmEditPatient", "modDailyInputAction", "modDailyInputJournal", "modGlobalReplacementAction",
        "modReplacementOperator", "frmReplacementDecision", "modTherapistWorkloadStrip",
        "modDailyChangeLedger", "modOutpatientSchedule", "frmOutpatientSchedule", "modOutpatientInSession",
        "modSchedulingConflict", "frmSchedulingConflict", "modOutpatientScheduleEdit",
        "modOutpatientScheduleManager", "frmOutpatientScheduleManager", "modCloseDayAction",
    }
    assert expected <= required
    assert len(REQUIRED_APP_COMPONENTS) == 25


def test_application_contract_requires_outpatient_authoritative_source():
    assert "OUTPATIENT_SCHEDULE" in REQUIRED_APP_SHEETS
    assert OUTPATIENT_SCHEDULE_HEADERS == (
        "PatientID", "Ασθενής", "Θεραπεία", "Ώρα", "Ημέρες", "Θεραπευτής",
    )
    source = inspect.getsource(assert_application_contract)
    assert "missing required sheet(s)" in source
    assert "OUTPATIENT_SCHEDULE header schema is invalid" in source


def test_application_contract_requires_daily_change_ledger_schema():
    assert "DAILY_CHANGE_LEDGER" in REQUIRED_APP_SHEETS
    assert DAILY_CHANGE_LEDGER_HEADERS == (
        "ChangeID", "Date", "ChangeType", "SubjectID", "Subject", "FromText",
        "ToText", "Reason", "SourceRow", "Status", "RestoredAt", "DisplayRow",
    )
    source = inspect.getsource(assert_application_contract)
    assert "DAILY_CHANGE_LEDGER header schema is invalid" in source


def test_daily_input_preview_defaults_to_known_good_app_source():
    source = inspect.getsource(preview_daily_input_sheet)
    assert '"OUTPATIENT_RECURRING_SMOKE.xlsm"' in source
    assert 'default=REPO_ROOT / "Rehab_Center_System_v27_1.xlsm"' not in source
    assert "assert_application_contract(source)" in source
    assert "assert_application_contract(preview)" in source


def test_application_contract_requires_windows_excel_component_inspection():
    source = inspect.getsource(assert_application_contract)
    assert 'sys.platform != "win32"' in source
    assert 'DispatchEx("Excel.Application")' in source
    assert "workbook.VBProject" in source
    assert "REQUIRED_APP_COMPONENTS" in source

def test_readonly_contract_disables_macros_before_open():
    """ReadOnly and EnableEvents=False do not replace macro execution protection."""
    source = inspect.getsource(assert_application_contract)
    security = source.index("excel.AutomationSecurity = 3")
    opened = source.index("excel.Workbooks.Open(")
    assert security < opened
    assert "ReadOnly=True" in source[opened:]


def test_ledger_identity_accepts_only_approved_embedded_source():
    from rehab_excel.application_contract import _assert_ledger_module_identity
    from rehab_excel.daily_change_ledger_in_place_vba import VBA_CODE

    class CodeModule:
        CountOfLines = len(VBA_CODE.splitlines())

        def Lines(self, first, count):
            assert first == 1
            assert count == self.CountOfLines
            return VBA_CODE.replace("\n", "\r\n") + "\r\n"

    class Component:
        pass

    Component.CodeModule = CodeModule()

    class Components:
        def Item(self, name):
            assert name == "modDailyChangeLedger"
            return Component()

    class Project:
        VBComponents = Components()

    _assert_ledger_module_identity(Project())


def test_ledger_identity_rejects_stale_embedded_source():
    import pytest
    from rehab_excel.application_contract import (
        ApplicationContractError, _assert_ledger_module_identity,
    )

    class CodeModule:
        CountOfLines = 1

        def Lines(self, first, count):
            return "Option Explicit"

    class Component:
        pass

    Component.CodeModule = CodeModule()

    class Components:
        def Item(self, name):
            return Component()

    class Project:
        VBComponents = Components()

    with pytest.raises(ApplicationContractError, match="identity mismatch"):
        _assert_ledger_module_identity(Project())


def test_ledger_identity_rejects_uninspectable_vba_without_leaking_com_error():
    import pytest
    from rehab_excel.application_contract import (
        ApplicationContractError, _assert_ledger_module_identity,
    )

    class Components:
        def Item(self, name):
            raise RuntimeError("PRIVATE_PATH_OR_SOURCE_MUST_NOT_LEAK")

    class Project:
        VBComponents = Components()

    with pytest.raises(ApplicationContractError, match="Could not verify embedded ledger VBA identity") as error:
        _assert_ledger_module_identity(Project())
    assert "PRIVATE_PATH_OR_SOURCE_MUST_NOT_LEAK" not in str(error.value)


def test_ledger_identity_accepts_approved_in_session_restore_guard_variant():
    from rehab_excel.application_contract import _assert_ledger_module_identity
    from rehab_excel.daily_change_ledger_in_place_vba import VBA_CODE
    from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba

    approved = build_in_session_modern_ledger_vba(VBA_CODE)
    # Excel's VBA editor is permitted to recase identifiers, not literals.
    class CodeModule:
        CountOfLines = len(approved.splitlines())

        def Lines(self, first, count):
            assert (first, count) == (1, self.CountOfLines)
            return approved.replace("Private Function", "PRIVATE FUNCTION")

    class Component:
        pass

    Component.CodeModule = CodeModule()

    class Components:
        def Item(self, name):
            assert name == "modDailyChangeLedger"
            return Component()

    class Project:
        VBComponents = Components()

    _assert_ledger_module_identity(Project())


def test_ledger_identity_rejects_modified_guard_literal():
    import pytest
    from rehab_excel.application_contract import (
        ApplicationContractError, _assert_ledger_module_identity,
    )
    from rehab_excel.daily_change_ledger_in_place_vba import VBA_CODE
    from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba

    approved = build_in_session_modern_ledger_vba(VBA_CODE)
    assert "vbObjectError + 2912" in approved
    tampered = approved.replace("vbObjectError + 2912", "vbObjectError + 2913", 1)

    class CodeModule:
        CountOfLines = len(tampered.splitlines())

        def Lines(self, first, count):
            return tampered

    class Component:
        pass

    Component.CodeModule = CodeModule()

    class Components:
        def Item(self, name):
            return Component()

    class Project:
        VBComponents = Components()

    with pytest.raises(ApplicationContractError, match="identity mismatch"):
        _assert_ledger_module_identity(Project())
