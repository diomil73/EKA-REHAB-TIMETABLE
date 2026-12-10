from __future__ import annotations

import inspect

from tools import diagnose_h10_v5_ledger_module_readonly as diagnostic


def test_v5_ledger_diagnostic_disables_macros_before_open():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open(")
    assert "excel.EnableEvents = False" in source
    assert "ReadOnly=True" in source
    assert "UpdateLinks=0" in source


def test_v5_ledger_diagnostic_requires_exact_modern_headers_and_module_source():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "from rehab_excel.daily_change_ledger_in_place_vba" in inspect.getsource(diagnostic)
    assert 'workbook.Worksheets("DAILY_CHANGE_LEDGER")' in source
    assert "actual_headers == HEADERS" in source
    assert "components.Item(MODULE_NAME)" in source
    assert "actual_canonical == expected_source" in source


def test_v5_ledger_diagnostic_is_read_only_and_never_saves():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "workbook.Close(SaveChanges=False)" in source
    assert "workbook.Save(" not in source
    assert "workbook.SaveAs(" not in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source


def test_v5_ledger_diagnostic_fails_closed_on_schema_or_module_mismatch():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "result = 0 if headers_match and source_match else 3" in source
    assert "SAFETY_STOP" in source
