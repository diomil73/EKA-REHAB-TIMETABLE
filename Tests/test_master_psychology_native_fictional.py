"""Static and fixture safety coverage; real Excel execution is PC-only."""
from hashlib import sha256
from pathlib import Path
import inspect

from openpyxl import load_workbook

from tools.diagnose_master_psychology_native_fictional import (
    EXPECTED_K, _make_fictional_fixture,
)
from rehab_excel.master_projection import build_master_projection
from rehab_excel.master_projection_writer import Win32ComMasterProjectionBackend


def test_fictional_fixture_projects_exact_psychology_without_real_patients(tmp_path):
    path = tmp_path / "fictional_source.xlsx"
    _make_fictional_fixture(path)
    before = sha256(path.read_bytes()).hexdigest()
    projected = build_master_projection(path)
    assert len(projected) == 1
    assert projected[0].psychology_display == EXPECTED_K
    assert projected[0].target_row == 3
    assert sha256(path.read_bytes()).hexdigest() == before
    wb = load_workbook(path, read_only=True)
    try:
        assert wb["PATIENT_PLANNER"]["Z2"].value == "ΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ"
        assert wb["MASTER_SCHEDULE"]["L1"].value == "ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ"
    finally:
        wb.close()


def test_native_master_backend_forces_disabled_macros_before_open():
    source = inspect.getsource(Win32ComMasterProjectionBackend.apply)
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open")


def test_native_psychology_cell_uses_explicit_text_format_before_value():
    source = inspect.getsource(Win32ComMasterProjectionBackend.apply_to_workbook)
    assert 'psychology_cell.NumberFormat = "@"' in source
    assert source.index('psychology_cell.NumberFormat = "@"') < source.index(
        "psychology_cell.Value = item.psychology_display"
    )
