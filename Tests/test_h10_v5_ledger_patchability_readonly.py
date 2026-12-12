"""Focused source-only safety checks for the new native read-only diagnostic."""
from __future__ import annotations

import inspect

from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from tools import diagnose_h10_v5_ledger_patchability_readonly as d


def test_source_classifier_identifies_supported_dry_run_path():
    assert d.classify_daily_input_source(DAILY_INPUT_MODULE_CODE) == "PATCHABLE_DRY_RUN_ONLY"


def test_source_classifier_recognizes_integrated_but_unapproved_source():
    source = (
        "ValidateDailyChangePayload parts\n"
        "PersistDailyChangePayload parts\n"
        "RefreshDailyChangeLedgerView\n"
    )
    assert d.classify_daily_input_source(source) == (
        "ALREADY_LEDGER_INTEGRATED_NEEDS_IDENTITY_REVIEW"
    )


def test_source_classifier_rejects_unknown_syntax():
    assert d.classify_daily_input_source("Option Explicit\n") == (
        "NOT_PATCHABLE_WITH_CURRENT_INSTALLER"
    )


def test_diagnostic_never_modifies_or_macro_executes_workbook():
    source = inspect.getsource(d.inspect)
    assert source.index("excel.AutomationSecurity = 3") < source.index(
        "excel.Workbooks.Open("
    )
    assert "ReadOnly=True" in source
    assert "workbook.Close(SaveChanges=False)" in source
    assert "sha256_file(candidate) != before" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "workbook.Save(" not in source
    assert "workbook.SaveAs(" not in source


def test_diagnostic_private_only_path_rejection(tmp_path, capsys):
    candidate = tmp_path / "does_not_exist.xlsm"
    assert d.inspect(candidate) == 2
    output = capsys.readouterr().out
    assert "PRIVATE_XLSM_REQUIRED" in output
    assert str(candidate) not in output
