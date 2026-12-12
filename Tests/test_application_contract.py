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
