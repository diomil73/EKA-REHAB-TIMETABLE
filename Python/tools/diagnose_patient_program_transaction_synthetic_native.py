"""Exercise grouped patient-program transactions in wholly synthetic native XLSM fixtures.

The script builds each workbook from scratch, injects only the renderer/transaction
VBA modules, and tests one-group, multi-group, explicit-clear, mixed-clear,
EFA repeated-clock, and forced-failure rollback paths.
It never opens a patient-care workbook or accepts a source-workbook argument.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from datetime import datetime, time
from pathlib import Path
import sys
import tempfile
import zipfile

from openpyxl import Workbook, load_workbook

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.patient_program_master_render_vba import (
    MASTER_RENDER_MODULE_CODE,
    MASTER_RENDER_MODULE_NAME,
    install_patient_program_master_render_module,
)
from rehab_excel.patient_program_transaction_vba import (
    PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
    install_patient_program_transaction_module,
)


class SyntheticPatientProgramNativeError(RuntimeError):
    """Synthetic native transaction fixture failed closed."""


PATIENT_ID = "SYNTH-P001"
OTHER_PATIENT_ID = "SYNTH-P002"
SOURCE_CELL = "B2"
OTHER_SOURCE_CELL = "B3"
EFA_SOURCE_CELL = "R2"

PLANNER_HEADERS = [
    "PatientID",
    "ΦΘ_Ώρα", "ΦΘ_Ημέρες", "ΦΘ_Θεραπευτής",
    "Ρομποτικό_Ώρα", "Ρομποτικό_Ημέρες", "Ρομποτικό_Θεραπευτής",
    "Πισίνα_Ώρα", "Πισίνα_Ημέρες",
    "Ανακλινόμενο_Ώρα", "Ανακλινόμενο_Ημέρες",
    "Εργο_Ώρα", "Εργο_Ημέρες", "Εργο_Θεραπευτής",
    "Λογο_Ώρα", "Λογο_Ημέρες", "Λογο_Θεραπευτής",
    "ΕΦΑ_Ώρα", "ΕΦΑ_Ημέρες",
    "Ψυχ_Ώρα", "Ψυχ_Ημέρες", "Ψυχ_Ψυχολόγος",
]
WEEKLY_HEADERS = [
    "PatientID", "Treatment", "Weekday", "StartTime", "Therapist", "SourceCell",
]
MASTER_HEADERS = [
    None, "Θάλαμος", "Ασθενής", "ΦΥΣΙΚΟΘΕΡΑΠΕΙΑ", "ΡΟΜΠΟΤΙΚΟ",
    "ΠΙΣΙΝΑ", "ΑΝΑΚΛΙΝΟΜΕΝΟ", "ΕΡΓΟΘΕΡΑΠΕΙΑ", "ΛΟΓΟΘΕΡΑΠΕΙΑ",
    "ΕΦΑ", "ΨΥΧΟΛΟΓΟΙ",
]

ROLLBACK_RENDERER_CODE = r'''Option Explicit

Public Sub RefreshMasterPatientProgram(ByVal patientId As String)
    ThisWorkbook.Worksheets("MASTER_SCHEDULE").Cells(2, 4).Value = "PARTIAL-WRITE"
    ThisWorkbook.Worksheets("MASTER_SCHEDULE").Cells(2, 12).Value = "INJECTED-FAILURE-SEEN"
    Err.Raise vbObjectError + 3901, "SyntheticRollbackRenderer", _
        "Injected synthetic failure after partial MASTER write"
End Sub
'''


def _build_synthetic_xlsx(path: Path) -> None:
    workbook = Workbook()
    default = workbook.active
    workbook.remove(default)

    patients = workbook.create_sheet("PATIENTS")
    patients.append(["PatientID", "Room", "Name"])
    patients.append([PATIENT_ID, "SYNTH-ROOM-01", "Synthetic Patient One"])
    patients.append([OTHER_PATIENT_ID, "SYNTH-ROOM-02", "Synthetic Patient Two"])

    planner = workbook.create_sheet("PATIENT_PLANNER")
    planner.append(PLANNER_HEADERS)
    first = [None] * len(PLANNER_HEADERS)
    second = [None] * len(PLANNER_HEADERS)
    first[0] = PATIENT_ID
    first[1] = time(8, 0)
    first[2] = "Δε"
    first[3] = "Old Synthetic Therapist"
    second[0] = OTHER_PATIENT_ID
    second[1] = time(10, 0)
    second[2] = "Τρ"
    second[3] = "Other Synthetic Therapist"
    planner.append(first)
    planner.append(second)

    weekly = workbook.create_sheet("PROGRAM_WEEKLY_SLOTS")
    weekly.append(WEEKLY_HEADERS)
    weekly.append([
        PATIENT_ID, "ΦΘ", "ΔΕ", time(8, 0), "Old Synthetic Therapist", SOURCE_CELL,
    ])
    weekly.append([
        OTHER_PATIENT_ID, "ΦΘ", "ΤΡ", time(10, 0), "Other Synthetic Therapist", OTHER_SOURCE_CELL,
    ])

    master = workbook.create_sheet("MASTER_SCHEDULE")
    master.append(MASTER_HEADERS)
    row_one = [None] * len(MASTER_HEADERS)
    row_one[1] = "SYNTH-ROOM-01"
    row_one[2] = "Synthetic Patient One"
    row_one[3] = "OLD MASTER P001"
    row_two = [None] * len(MASTER_HEADERS)
    row_two[1] = "SYNTH-ROOM-02"
    row_two[2] = "Synthetic Patient Two"
    row_two[3] = "OLD MASTER P002"
    master.append(row_one)
    master.append(row_two)

    workbook.save(path)
    workbook.close()


def _excel_factory():
    if sys.platform != "win32":
        raise SyntheticPatientProgramNativeError("Windows + native Excel required")
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        raise SyntheticPatientProgramNativeError("pywin32 is required") from None
    return win32com.client.DispatchEx("Excel.Application")


def _new_macro_enabled_fixture(xlsx_path: Path, xlsm_path: Path, *, rollback: bool):
    app = None
    workbook = None
    stage = "create isolated Excel instance"
    try:
        app = _excel_factory()
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.ScreenUpdating = False
        app.AutomationSecurity = 1
        stage = "open newly generated synthetic XLSX"
        workbook = app.Workbooks.Open(
            str(xlsx_path.resolve()), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        stage = "save fresh synthetic workbook as XLSM"
        workbook.SaveAs(str(xlsm_path.resolve()), FileFormat=52)
        if bool(workbook.ReadOnly):
            raise SyntheticPatientProgramNativeError("Synthetic XLSM opened read-only")
        stage = "access fresh synthetic VBA project"
        if int(workbook.VBProject.Protection) != 0:
            raise SyntheticPatientProgramNativeError("Synthetic VBA project is protected")

        stage = "install synthetic renderer or rollback shim"
        if rollback:
            component = workbook.VBProject.VBComponents.Add(1)
            component.Name = MASTER_RENDER_MODULE_NAME
            component.CodeModule.AddFromString(ROLLBACK_RENDERER_CODE)
        else:
            install_patient_program_master_render_module(workbook.VBProject)

        stage = "install isolated grouped transaction module"
        install_patient_program_transaction_module(workbook.VBProject)
        stage = "save baseline synthetic XLSM with installed VBA modules"
        workbook.Save()
        return app, workbook
    except Exception as exc:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        if isinstance(exc, SyntheticPatientProgramNativeError):
            raise
        raise SyntheticPatientProgramNativeError(
            f"Synthetic workbook preparation failed at {stage}: {type(exc).__name__}"
        ) from None


def _response(*, multi_group: bool) -> str:
    if multi_group:
        records = [
            ("ΔΕ", "09:00"),
            ("ΤΡ", "11:00"),
        ]
    else:
        records = [
            ("ΔΕ", "09:00"),
            ("ΤΕ", "09:00"),
        ]
    lines = [f"OK\t{PATIENT_ID}"]
    for weekday, clock in records:
        lines.append(
            f"SLOT\t{PATIENT_ID}\tΦΘ\t{weekday}\t{clock}"
            f"\tNew Synthetic Therapist\t{SOURCE_CELL}"
        )
    return "\n".join(lines)


def _efa_repeated_day_response() -> str:
    return "\n".join([
        f"OK\t{PATIENT_ID}",
        f"SLOT\t{PATIENT_ID}\tΕΦΑ\tΔΕ\t09:00\t\t{EFA_SOURCE_CELL}",
        f"SLOT\t{PATIENT_ID}\tΕΦΑ\tΔΕ\t10:00\t\t{EFA_SOURCE_CELL}",
    ])


def _mixed_clear_slot_response() -> str:
    return "\n".join([
        f"OK\t{PATIENT_ID}",
        f"SLOT\t{PATIENT_ID}\tΕργο\tΔΕ\t09:00\t\tL2",
        f"CLEAR\t{PATIENT_ID}\tΦΘ\t{SOURCE_CELL}",
    ])


def _clear_then_slot_same_treatment_response() -> str:
    return "\n".join([
        f"OK\t{PATIENT_ID}",
        f"CLEAR\t{PATIENT_ID}\tΦΘ\t{SOURCE_CELL}",
        f"SLOT\t{PATIENT_ID}\tΦΘ\tΔΕ\t09:00\tNew Synthetic Therapist\t{SOURCE_CELL}",
    ])


def _overlap_with_unchanged_treatment_response() -> str:
    return "\n".join([
        f"OK\t{PATIENT_ID}",
        f"SLOT\t{PATIENT_ID}\tΕργο\tΔΕ\t08:30\t\tL2",
    ])


def _legacy_only_overlap_response() -> str:
    return "\n".join([
        f"OK\t{PATIENT_ID}",
        f"SLOT\t{PATIENT_ID}\tΕργο\tΤΡ\t08:30\t\tL2",
    ])

def _cell_text(worksheet, row: int, column: int) -> str:
    cell = worksheet.Cells(row, column)
    value = cell.Value
    if value is None:
        return ""
    if isinstance(value, (datetime, time)):
        return value.strftime("%H:%M")
    # Excel COM commonly exposes a time-only cell as a numeric day fraction
    # (for example 0.375 for 09:00), not as datetime.time. Only interpret
    # fractional values as clocks when the cell's number format is time-like.
    if (
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and 0 <= value < 1
        and ":" in str(cell.NumberFormat)
    ):
        total_minutes = round(float(value) * 24 * 60) % (24 * 60)
        hours, minutes = divmod(total_minutes, 60)
        return f"{hours:02d}:{minutes:02d}"
    return str(value)


def _assert_other_patient_unchanged(workbook) -> None:
    planner = workbook.Worksheets("PATIENT_PLANNER")
    weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
    master = workbook.Worksheets("MASTER_SCHEDULE")
    assert _cell_text(planner, 3, 2) == "10:00"
    assert _cell_text(planner, 3, 3) == "Τρ"
    assert _cell_text(planner, 3, 4) == "Other Synthetic Therapist"
    assert _cell_text(weekly, 3, 1) == OTHER_PATIENT_ID
    assert _cell_text(weekly, 3, 4) == "10:00"
    assert _cell_text(weekly, 3, 6) == OTHER_SOURCE_CELL
    assert _cell_text(master, 3, 4) == "OLD MASTER P002"


def _assert_original_target_state(workbook) -> None:
    planner = workbook.Worksheets("PATIENT_PLANNER")
    weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
    master = workbook.Worksheets("MASTER_SCHEDULE")
    assert _cell_text(planner, 2, 2) == "08:00"
    assert _cell_text(planner, 2, 3) == "Δε"
    assert _cell_text(planner, 2, 4) == "Old Synthetic Therapist"
    assert _cell_text(weekly, 2, 1) == PATIENT_ID
    assert _cell_text(weekly, 2, 2) == "ΦΘ"
    assert _cell_text(weekly, 2, 3) == "ΔΕ"
    assert _cell_text(weekly, 2, 4) == "08:00"
    assert _cell_text(weekly, 2, 6) == SOURCE_CELL
    assert _cell_text(weekly, 4, 1) == ""
    assert _cell_text(master, 2, 4) == "OLD MASTER P001"
    assert _cell_text(master, 2, 8) == ""
    _assert_other_patient_unchanged(workbook)


def _assert_legacy_only_target_state(workbook) -> None:
    planner = workbook.Worksheets("PATIENT_PLANNER")
    weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
    master = workbook.Worksheets("MASTER_SCHEDULE")
    assert _cell_text(planner, 2, 2) == "08:00"
    assert _cell_text(planner, 2, 3) == "Καθ/να"
    assert _cell_text(planner, 2, 4) == "Old Synthetic Therapist"
    assert _cell_text(planner, 2, 8) == "12:00"
    assert _cell_text(planner, 2, 9) == "Καθημερινά"
    assert _cell_text(planner, 2, 10) == "13:00"
    assert _cell_text(planner, 2, 11) == "Καθημερινό"
    assert _cell_text(planner, 2, 20) == "14:00"
    assert _cell_text(planner, 2, 21) == "Δ-Τρ-Τε-Πε-Π"
    assert _cell_text(weekly, 2, 1) == ""
    assert _cell_text(weekly, 3, 1) == OTHER_PATIENT_ID
    assert _cell_text(master, 2, 4) == "OLD MASTER P001"
    assert _cell_text(master, 2, 8) == ""
    _assert_other_patient_unchanged(workbook)


def _component_source(workbook, component_name: str) -> str:
    components = workbook.VBProject.VBComponents
    for index in range(1, int(components.Count) + 1):
        component = components.Item(index)
        if str(component.Name).casefold() == component_name.casefold():
            module = component.CodeModule
            count = int(module.CountOfLines)
            return str(module.Lines(1, count)) if count else ""
    raise SyntheticPatientProgramNativeError(
        f"Expected VBA component missing after reopen: {component_name}"
    )


def _assert_module_source(workbook, component_name: str, expected: str) -> None:
    actual = _component_source(workbook, component_name)
    canonical_actual = actual.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    canonical_expected = expected.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    if canonical_actual != canonical_expected:
        raise SyntheticPatientProgramNativeError(
            f"VBA source readback mismatch after reopen: {component_name}"
        )


def _open_readonly(path: Path):
    app = None
    workbook = None
    try:
        app = _excel_factory()
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AutomationSecurity = 3
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise SyntheticPatientProgramNativeError("Readback workbook is not read-only")
        return app, workbook
    except Exception:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        raise


def _run_success_case(output: Path, *, multi_group: bool) -> dict[str, str]:
    with tempfile.TemporaryDirectory(prefix="diomil-grouped-synthetic-") as temp:
        xlsx = Path(temp) / "synthetic-source.xlsx"
        _build_synthetic_xlsx(xlsx)
        app, workbook = _new_macro_enabled_fixture(
            xlsx, output, rollback=False,
        )
        try:
            # Low macro security is scoped to this newly generated, macro-only synthetic fixture.
            app.AutomationSecurity = 1
            app.EnableEvents = False
            app.Run(
                f"'{workbook.Name}'!PersistGroupedPatientProgram",
                PATIENT_ID,
                _response(multi_group=multi_group),
            )
            if not bool(workbook.Saved):
                raise SyntheticPatientProgramNativeError(
                    "Transaction returned without saving the synthetic workbook"
                )
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    app, workbook = _open_readonly(output)
    try:
        _assert_module_source(workbook, MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE)
        _assert_module_source(
            workbook, PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
            PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
        )
        planner = workbook.Worksheets("PATIENT_PLANNER")
        weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
        master = workbook.Worksheets("MASTER_SCHEDULE")
        expected_master = (
            "09:00\nΔε\nNew Synthetic Therapist\n\n"
            "11:00\nΤρ\nNew Synthetic Therapist"
            if multi_group
            else "09:00\nΔε-Τε\nNew Synthetic Therapist"
        )
        observed_master = _cell_text(master, 2, 4).replace("\r\n", "\n").replace("\r", "\n")
        if observed_master != expected_master:
            raise SyntheticPatientProgramNativeError(
                f"MASTER grouped readback mismatch: {observed_master!r}"
            )
        if multi_group:
            if any(_cell_text(planner, 2, col) for col in (2, 3, 4)):
                raise SyntheticPatientProgramNativeError(
                    "Multi-group legacy PATIENT_PLANNER cells were not cleared"
                )
        else:
            if _cell_text(planner, 2, 2) != "09:00" or _cell_text(planner, 2, 3) != "Δε-Τε":
                raise SyntheticPatientProgramNativeError(
                    "Single-group legacy PATIENT_PLANNER mirror mismatch"
                )
            if _cell_text(planner, 2, 4) != "New Synthetic Therapist":
                raise SyntheticPatientProgramNativeError(
                    "Single-group legacy provider mirror mismatch"
                )
        patient_rows = []
        row = 2
        while _cell_text(weekly, row, 1):
            if _cell_text(weekly, row, 1) == PATIENT_ID:
                patient_rows.append(row)
            row += 1
        if len(patient_rows) != 2:
            raise SyntheticPatientProgramNativeError(
                f"Expected two target weekly rows, observed {len(patient_rows)}"
            )
        _assert_other_patient_unchanged(workbook)
        return {
            "master": observed_master,
            "target_weekly_rows": str(len(patient_rows)),
            "legacy_mode": "cleared" if multi_group else "single-group mirror",
        }
    finally:
        workbook.Close(SaveChanges=False)
        app.Quit()


def _run_efa_repeated_day_case(output: Path) -> dict[str, str]:
    with tempfile.TemporaryDirectory(prefix="diomil-efa-repeat-synthetic-") as temp:
        xlsx = Path(temp) / "synthetic-source.xlsx"
        _build_synthetic_xlsx(xlsx)
        app, workbook = _new_macro_enabled_fixture(xlsx, output, rollback=False)
        try:
            app.AutomationSecurity = 1
            app.EnableEvents = False
            app.Run(
                f"'{workbook.Name}'!PersistGroupedPatientProgram",
                PATIENT_ID,
                _efa_repeated_day_response(),
            )
            if not bool(workbook.Saved):
                raise SyntheticPatientProgramNativeError(
                    "EFA repeated-day transaction returned without saving"
                )
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    app, workbook = _open_readonly(output)
    try:
        _assert_module_source(workbook, MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE)
        _assert_module_source(
            workbook, PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
            PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
        )
        planner = workbook.Worksheets("PATIENT_PLANNER")
        weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
        master = workbook.Worksheets("MASTER_SCHEDULE")
        expected = "09:00\nΔε\n\n10:00\nΔε"
        observed = _cell_text(master, 2, 10).replace("\r\n", "\n").replace("\r", "\n")
        if observed != expected:
            raise SyntheticPatientProgramNativeError(
                f"EFA repeated-weekday MASTER readback mismatch: {observed!r}"
            )
        if _cell_text(planner, 2, 18) or _cell_text(planner, 2, 19):
            raise SyntheticPatientProgramNativeError(
                "EFA multiple-clock legacy cells were not cleared"
            )
        if _cell_text(planner, 2, 2) != "08:00" or _cell_text(planner, 2, 4) != "Old Synthetic Therapist":
            raise SyntheticPatientProgramNativeError(
                "Unchanged ΦΘ legacy mirror was modified by EFA transaction"
            )
        if _cell_text(master, 2, 4) != "08:00\nΔε\nOld Synthetic Therapist":
            raise SyntheticPatientProgramNativeError(
                "Unchanged ΦΘ MASTER projection was modified by EFA transaction"
            )
        efa_rows = []
        row = 2
        while _cell_text(weekly, row, 1):
            if _cell_text(weekly, row, 1) == PATIENT_ID and _cell_text(weekly, row, 2) == "ΕΦΑ":
                efa_rows.append(row)
            row += 1
        if len(efa_rows) != 2:
            raise SyntheticPatientProgramNativeError(
                f"Expected two same-weekday EFA rows, observed {len(efa_rows)}"
            )
        if [_cell_text(weekly, row, 4) for row in efa_rows] != ["09:00", "10:00"]:
            raise SyntheticPatientProgramNativeError("EFA distinct start times did not round-trip")
        _assert_other_patient_unchanged(workbook)
        return {"master": observed, "efa_rows": str(len(efa_rows))}
    finally:
        workbook.Close(SaveChanges=False)
        app.Quit()


def _run_mixed_clear_case(output: Path) -> dict[str, str]:
    with tempfile.TemporaryDirectory(prefix="diomil-grouped-mixed-clear-synthetic-") as temp:
        xlsx = Path(temp) / "synthetic-source.xlsx"
        _build_synthetic_xlsx(xlsx)
        app, workbook = _new_macro_enabled_fixture(xlsx, output, rollback=False)
        try:
            app.AutomationSecurity = 1
            app.EnableEvents = False
            app.Run(
                f"'{workbook.Name}'!PersistGroupedPatientProgram",
                PATIENT_ID,
                _mixed_clear_slot_response(),
            )
            if not bool(workbook.Saved):
                raise SyntheticPatientProgramNativeError(
                    "Mixed SLOT+CLEAR transaction returned without saving"
                )
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    app, workbook = _open_readonly(output)
    try:
        _assert_module_source(workbook, MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE)
        _assert_module_source(
            workbook, PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
            PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
        )
        planner = workbook.Worksheets("PATIENT_PLANNER")
        weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
        master = workbook.Worksheets("MASTER_SCHEDULE")
        if any(_cell_text(planner, 2, col) for col in (2, 3, 4)):
            raise SyntheticPatientProgramNativeError(
                "Explicit ΦΘ clear did not clear legacy PATIENT_PLANNER cells"
            )
        if _cell_text(master, 2, 4):
            raise SyntheticPatientProgramNativeError(
                "Explicit ΦΘ clear did not clear MASTER display"
            )

        target_rows = []
        for row in range(2, 8):
            if _cell_text(weekly, row, 1) == PATIENT_ID:
                target_rows.append(row)
        if len(target_rows) != 1:
            raise SyntheticPatientProgramNativeError(
                f"Mixed clear expected one remaining target row, observed {len(target_rows)}"
            )
        row = target_rows[0]
        if (
            _cell_text(weekly, row, 2) != "Εργο"
            or _cell_text(weekly, row, 3) != "ΔΕ"
            or _cell_text(weekly, row, 4) != "09:00"
            or _cell_text(weekly, row, 6) != "L2"
        ):
            raise SyntheticPatientProgramNativeError(
                "Mixed clear did not preserve the replacement Εργο partition"
            )
        if _cell_text(planner, 2, 12) != "09:00" or _cell_text(planner, 2, 13) != "Δε":
            raise SyntheticPatientProgramNativeError(
                "Mixed clear did not preserve the single-group Εργο legacy mirror"
            )
        if _cell_text(master, 2, 8) != "09:00\nΔε":
            raise SyntheticPatientProgramNativeError(
                "Mixed clear did not render the replacement Εργο MASTER cell"
            )
        _assert_other_patient_unchanged(workbook)
        return {
            "mode": "mixed SLOT+CLEAR",
            "remaining_target_weekly_rows": str(len(target_rows)),
        }
    finally:
        workbook.Close(SaveChanges=False)
        app.Quit()



DIAGNOSTIC_ERROR_CAPTURE_MODULE_NAME = "DIOMILDiagnosticCapture"
DIAGNOSTIC_ERROR_CAPTURE_MODULE_CODE = """Option Explicit

Public Function DIOMILCapturePersistError(ByVal patientId As String, ByVal response As String) As String
    On Error GoTo CaptureFailure
    PersistGroupedPatientProgram patientId, response
    DIOMILCapturePersistError = "NO_ERROR"
    Exit Function

CaptureFailure:
    DIOMILCapturePersistError = CStr(Err.Number) & vbTab & Err.Description
End Function
"""


def _install_diagnostic_error_capture(workbook) -> None:
    component = workbook.VBProject.VBComponents.Add(1)
    component.Name = DIAGNOSTIC_ERROR_CAPTURE_MODULE_NAME
    component.CodeModule.AddFromString(DIAGNOSTIC_ERROR_CAPTURE_MODULE_CODE)
    workbook.Save()


def _invoke_with_captured_vba_error(app, workbook, response: str) -> str:
    result = app.Run(
        f"'{workbook.Name}'!DIOMILCapturePersistError",
        PATIENT_ID,
        response,
    )
    return str(result)


def _run_rejection_case(output: Path, response: str, expected_error: str) -> dict[str, str]:
    with tempfile.TemporaryDirectory(prefix="diomil-grouped-rejection-") as temp:
        xlsx = Path(temp) / "synthetic-source.xlsx"
        _build_synthetic_xlsx(xlsx)
        app, workbook = _new_macro_enabled_fixture(xlsx, output, rollback=False)
        try:
            app.AutomationSecurity = 1
            app.EnableEvents = False
            _install_diagnostic_error_capture(workbook)
            caught_error = _invoke_with_captured_vba_error(app, workbook, response)
            if not caught_error or caught_error == "NO_ERROR":
                raise SyntheticPatientProgramNativeError(
                    "Invalid grouped transaction response was accepted"
                )
            if expected_error.casefold() not in caught_error.casefold():
                raise SyntheticPatientProgramNativeError(
                    "Grouped transaction was rejected for an unexpected reason"
                )
            if not bool(workbook.Saved):
                raise SyntheticPatientProgramNativeError(
                    "Rejected grouped transaction changed the synthetic workbook"
                )
            _assert_original_target_state(workbook)
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    app, workbook = _open_readonly(output)
    try:
        _assert_original_target_state(workbook)
    finally:
        workbook.Close(SaveChanges=False)
        app.Quit()
    return {"rejected_before_write": "YES", "expected_error": expected_error}


def _run_legacy_only_overlap_rejection(output: Path) -> dict[str, str]:
    with tempfile.TemporaryDirectory(prefix="diomil-legacy-only-overlap-") as temp:
        xlsx = Path(temp) / "synthetic-source.xlsx"
        _build_synthetic_xlsx(xlsx)
        source_workbook = load_workbook(xlsx)
        try:
            weekly_source = source_workbook["PROGRAM_WEEKLY_SLOTS"]
            planner_source = source_workbook["PATIENT_PLANNER"]
            for column in range(1, 7):
                weekly_source.cell(2, column).value = None
            planner_source.cell(2, 3).value = "Καθ/να"
            planner_source.cell(2, 8).value = time(12, 0)
            planner_source.cell(2, 9).value = "Καθημερινά"
            planner_source.cell(2, 10).value = time(13, 0)
            planner_source.cell(2, 11).value = "Καθημερινό"
            planner_source.cell(2, 20).value = time(14, 0)
            planner_source.cell(2, 21).value = "Δ-Τρ-Τε-Πε-Π"
            source_workbook.save(xlsx)
        finally:
            source_workbook.close()

        app, workbook = _new_macro_enabled_fixture(xlsx, output, rollback=False)
        try:
            app.AutomationSecurity = 1
            app.EnableEvents = False
            caught_error = ""
            _install_diagnostic_error_capture(workbook)
            caught_error = _invoke_with_captured_vba_error(
                app, workbook, _legacy_only_overlap_response()
            )
            expected_error = "Grouped patient programme contains overlapping treatment intervals"
            if not caught_error:
                raise SyntheticPatientProgramNativeError(
                    "Incoming slot was accepted despite a legacy-only patient schedule overlap"
                )
            if expected_error.casefold() not in caught_error.casefold():
                raise SyntheticPatientProgramNativeError(
                    "Legacy-only overlap was rejected for an unexpected reason"
                )
            if not bool(workbook.Saved):
                raise SyntheticPatientProgramNativeError(
                    "Legacy-only overlap rejection changed the synthetic workbook"
                )
            _assert_legacy_only_target_state(workbook)
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    app, workbook = _open_readonly(output)
    try:
        _assert_module_source(workbook, MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE)
        _assert_module_source(
            workbook, PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
            PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
        )
        _assert_legacy_only_target_state(workbook)
    finally:
        workbook.Close(SaveChanges=False)
        app.Quit()
    return {
        "rejected_before_write": "YES",
        "expected_error": "legacy-only PATIENT_PLANNER overlap",
    }


def _run_rollback_case(output: Path) -> None:
    with tempfile.TemporaryDirectory(prefix="diomil-grouped-rollback-") as temp:
        xlsx = Path(temp) / "synthetic-source.xlsx"
        _build_synthetic_xlsx(xlsx)
        app, workbook = _new_macro_enabled_fixture(
            xlsx, output, rollback=True,
        )
        try:
            # Low macro security is scoped to this newly generated, macro-only synthetic fixture.
            app.AutomationSecurity = 1
            app.EnableEvents = False
            caught_failure = False
            try:
                app.Run(
                    f"'{workbook.Name}'!PersistGroupedPatientProgram",
                    PATIENT_ID,
                    _response(multi_group=False),
                )
            except Exception:
                caught_failure = True
            if not caught_failure:
                raise SyntheticPatientProgramNativeError(
                    "Injected MASTER failure did not stop the transaction"
                )

            planner = workbook.Worksheets("PATIENT_PLANNER")
            weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
            master = workbook.Worksheets("MASTER_SCHEDULE")
            if _cell_text(planner, 2, 2) != "08:00" or _cell_text(planner, 2, 3) != "Δε":
                raise SyntheticPatientProgramNativeError(
                    "Rollback did not restore PATIENT_PLANNER values"
                )
            if _cell_text(planner, 2, 4) != "Old Synthetic Therapist":
                raise SyntheticPatientProgramNativeError(
                    "Rollback did not restore PATIENT_PLANNER provider"
                )
            if _cell_text(weekly, 2, 1) != PATIENT_ID or _cell_text(weekly, 2, 4) != "08:00":
                raise SyntheticPatientProgramNativeError(
                    "Rollback did not restore PROGRAM_WEEKLY_SLOTS"
                )
            if _cell_text(weekly, 4, 1):
                raise SyntheticPatientProgramNativeError(
                    "Rollback left an appended weekly row behind"
                )
            if bool(app.EnableEvents):
                raise SyntheticPatientProgramNativeError(
                    "Rollback did not restore the prior disabled event state"
                )
            if _cell_text(master, 2, 4) != "OLD MASTER P001":
                raise SyntheticPatientProgramNativeError(
                    "Rollback did not restore MASTER after partial renderer write"
                )
            if _cell_text(master, 2, 12) != "INJECTED-FAILURE-SEEN":
                raise SyntheticPatientProgramNativeError(
                    "Injected renderer failure was not reached after partial MASTER write"
                )
            _assert_other_patient_unchanged(workbook)
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    app, workbook = _open_readonly(output)
    try:
        _assert_module_source(workbook, MASTER_RENDER_MODULE_NAME, ROLLBACK_RENDERER_CODE)
        _assert_module_source(
            workbook, PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
            PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
        )
        planner = workbook.Worksheets("PATIENT_PLANNER")
        weekly = workbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
        master = workbook.Worksheets("MASTER_SCHEDULE")
        if _cell_text(planner, 2, 2) != "08:00" or _cell_text(planner, 2, 3) != "Δε":
            raise SyntheticPatientProgramNativeError("Disk readback shows planner changed after rollback")
        if _cell_text(weekly, 2, 4) != "08:00" or _cell_text(weekly, 2, 1) != PATIENT_ID:
            raise SyntheticPatientProgramNativeError("Disk readback shows weekly source changed after rollback")
        if _cell_text(weekly, 4, 1):
            raise SyntheticPatientProgramNativeError("Disk readback shows appended row after rollback")
        if _cell_text(master, 2, 4) != "OLD MASTER P001":
            raise SyntheticPatientProgramNativeError("Disk readback shows MASTER changed after rollback")
        if _cell_text(master, 2, 12):
            raise SyntheticPatientProgramNativeError("Test-only injected failure marker was persisted")
        _assert_other_patient_unchanged(workbook)
    finally:
        workbook.Close(SaveChanges=False)
        app.Quit()



def _write_verified_evidence_manifest(
    output_dir: Path,
    outputs: dict[str, Path],
    *,
    expected_count: int = 8,
    manifest_name: str = "DIOMIL_SYNTH_GROUPED_EVIDENCE.json",
    scope: str = "EIGHT_SYNTHETIC_NATIVE_CASES_ONLY",
) -> Path:
    """Record closed native XLSM artifacts; this is not operational acceptance."""
    if len(outputs) != expected_count or len({str(p.resolve()) for p in outputs.values()}) != expected_count:
        expected_label = "eight" if expected_count == 8 else str(expected_count)
        raise SyntheticPatientProgramNativeError(
            f"Expected {expected_label} distinct native synthetic output files"
        )
    evidence = {}
    for case, path in outputs.items():
        candidate = path.resolve()
        if candidate.parent != output_dir.resolve() or candidate.suffix.lower() != ".xlsm":
            raise SyntheticPatientProgramNativeError(
                "Synthetic evidence file is outside the expected output directory"
            )
        if not candidate.is_file() or candidate.stat().st_size <= 0:
            raise SyntheticPatientProgramNativeError(
                f"Native synthetic output is missing or empty for {case}"
            )
        try:
            with zipfile.ZipFile(candidate, "r") as package:
                if "xl/vbaProject.bin" not in package.namelist():
                    raise SyntheticPatientProgramNativeError(
                        f"Native XLSM output does not contain its VBA project for {case}"
                    )
                corrupt = package.testzip()
                if corrupt is not None:
                    raise SyntheticPatientProgramNativeError(
                        f"Native XLSM output contains a corrupt ZIP member for {case}"
                    )
        except (OSError, zipfile.BadZipFile, zipfile.LargeZipFile) as exc:
            raise SyntheticPatientProgramNativeError(
                f"Native XLSM output package cannot be verified for {case}"
            ) from exc
        digest = hashlib.sha256()
        with candidate.open("rb") as stream:
            for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(chunk)
        evidence[case] = {
            "filename": candidate.name,
            "size_bytes": candidate.stat().st_size,
            "sha256": digest.hexdigest(),
            "zip_integrity": "GREEN",
            "vba_project_present": True,
        }

    manifest_path = output_dir / manifest_name
    payload = {
        "schema_version": 1,
        "scope": scope,
        "operational_acceptance": False,
        "crash_durable_save_proven": False,
        "case_count": expected_count,
        "outputs": evidence,
    }
    # Exclusive creation preserves any prior diagnostic evidence, including on retry.
    with manifest_path.open("x", encoding="utf-8") as target:
        json.dump(payload, target, ensure_ascii=False, indent=2, sort_keys=True)
        target.write("\n")
    return manifest_path


def diagnose_synthetic_grouped_transaction(output_dir: str | Path) -> dict[str, object]:
    if sys.platform != "win32":
        raise SyntheticPatientProgramNativeError("Windows + native Excel required")
    output = Path(output_dir).resolve()
    # A previous diagnostic directory may contain irreplaceable forensic XLSM files.
    # Require a brand-new output directory rather than mixing runs.
    output.mkdir(parents=True, exist_ok=False)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    outputs = {
        "single": output / f"DIOMIL_SYNTH_GROUPED_SINGLE_{stamp}.xlsm",
        "multi": output / f"DIOMIL_SYNTH_GROUPED_MULTI_{stamp}.xlsm",
        "efa_repeat": output / f"DIOMIL_SYNTH_GROUPED_EFA_REPEAT_{stamp}.xlsm",
        "mixed_clear": output / f"DIOMIL_SYNTH_GROUPED_MIXED_CLEAR_{stamp}.xlsm",
        "reject_clear_slot_order": output / f"DIOMIL_SYNTH_GROUPED_REJECT_CLEAR_SLOT_{stamp}.xlsm",
        "reject_unchanged_overlap": output / f"DIOMIL_SYNTH_GROUPED_REJECT_UNCHANGED_OVERLAP_{stamp}.xlsm",
        "reject_legacy_only_overlap": output / f"DIOMIL_SYNTH_GROUPED_REJECT_LEGACY_ONLY_OVERLAP_{stamp}.xlsm",
        "rollback": output / f"DIOMIL_SYNTH_GROUPED_ROLLBACK_{stamp}.xlsm",
    }
    if any(path.exists() for path in outputs.values()):
        raise SyntheticPatientProgramNativeError("Synthetic output collision; no overwrite")
    single = _run_success_case(outputs["single"], multi_group=False)
    multi = _run_success_case(outputs["multi"], multi_group=True)
    efa_repeat = _run_efa_repeated_day_case(outputs["efa_repeat"])
    mixed_clear = _run_mixed_clear_case(outputs["mixed_clear"])
    clear_slot_rejection = _run_rejection_case(
        outputs["reject_clear_slot_order"],
        _clear_then_slot_same_treatment_response(),
        "Treatment cannot contain both SLOT and CLEAR records",
    )
    unchanged_overlap_rejection = _run_rejection_case(
        outputs["reject_unchanged_overlap"],
        _overlap_with_unchanged_treatment_response(),
        "Grouped patient programme contains overlapping treatment intervals",
    )
    legacy_only_overlap_rejection = _run_legacy_only_overlap_rejection(
        outputs["reject_legacy_only_overlap"],
    )
    _run_rollback_case(outputs["rollback"])
    evidence_manifest = _write_verified_evidence_manifest(output, outputs)
    return {
        "evidence_manifest": str(evidence_manifest),
        "single_group": single,
        "multi_group": multi,
        "efa_same_weekday_distinct_times": efa_repeat,
        "mixed_slot_and_clear": mixed_clear,
        "clear_then_slot_same_treatment_rejection": clear_slot_rejection,
        "incoming_vs_unchanged_partition_overlap_rejection": unchanged_overlap_rejection,
        "incoming_vs_legacy_only_partition_overlap_rejection": legacy_only_overlap_rejection,
        "rollback": "three-surface in-memory restore and unchanged disk readback verified",
        "outputs": {key: str(value) for key, value in outputs.items()},
    }


def diagnose_synthetic_grouped_nonrollback_transaction(
    output_dir: str | Path,
) -> dict[str, object]:
    """Run the seven success/rejection cases only; deliberately omit rollback."""
    if sys.platform != "win32":
        raise SyntheticPatientProgramNativeError("Windows + native Excel required")
    output = Path(output_dir).resolve()
    output.mkdir(parents=True, exist_ok=False)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    outputs = {
        "single": output / f"DIOMIL_SYNTH_GROUPED_SINGLE_{stamp}.xlsm",
        "multi": output / f"DIOMIL_SYNTH_GROUPED_MULTI_{stamp}.xlsm",
        "efa_repeat": output / f"DIOMIL_SYNTH_GROUPED_EFA_REPEAT_{stamp}.xlsm",
        "mixed_clear": output / f"DIOMIL_SYNTH_GROUPED_MIXED_CLEAR_{stamp}.xlsm",
        "reject_clear_slot_order": output / f"DIOMIL_SYNTH_GROUPED_REJECT_CLEAR_SLOT_{stamp}.xlsm",
        "reject_unchanged_overlap": output / f"DIOMIL_SYNTH_GROUPED_REJECT_UNCHANGED_OVERLAP_{stamp}.xlsm",
        "reject_legacy_only_overlap": output / f"DIOMIL_SYNTH_GROUPED_REJECT_LEGACY_ONLY_OVERLAP_{stamp}.xlsm",
    }
    if any(path.exists() for path in outputs.values()):
        raise SyntheticPatientProgramNativeError("Synthetic output collision; no overwrite")
    single = _run_success_case(outputs["single"], multi_group=False)
    multi = _run_success_case(outputs["multi"], multi_group=True)
    efa_repeat = _run_efa_repeated_day_case(outputs["efa_repeat"])
    mixed_clear = _run_mixed_clear_case(outputs["mixed_clear"])
    clear_slot_rejection = _run_rejection_case(
        outputs["reject_clear_slot_order"],
        _clear_then_slot_same_treatment_response(),
        "Treatment cannot contain both SLOT and CLEAR records",
    )
    unchanged_overlap_rejection = _run_rejection_case(
        outputs["reject_unchanged_overlap"],
        _overlap_with_unchanged_treatment_response(),
        "Grouped patient programme contains overlapping treatment intervals",
    )
    legacy_only_overlap_rejection = _run_legacy_only_overlap_rejection(outputs["reject_legacy_only_overlap"])
    evidence_manifest = _write_verified_evidence_manifest(
        output,
        outputs,
        expected_count=7,
        manifest_name="DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json",
        scope="SEVEN_SYNTHETIC_NONROLLBACK_CASES_ONLY",
    )
    return {
        "evidence_manifest": str(evidence_manifest),
        "single_group": single,
        "multi_group": multi,
        "efa_same_weekday_distinct_times": efa_repeat,
        "mixed_slot_and_clear": mixed_clear,
        "clear_then_slot_same_treatment_rejection": clear_slot_rejection,
        "incoming_vs_unchanged_partition_overlap_rejection": unchanged_overlap_rejection,
        "incoming_vs_legacy_only_partition_overlap_rejection": legacy_only_overlap_rejection,
        "outputs": {key: str(value) for key, value in outputs.items()},
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Run native grouped transaction success and rollback on synthetic XLSM fixtures"
    )
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument(
        "--non-rollback-only",
        action="store_true",
        help="Run the seven success/rejection cases without invoking rollback",
    )
    args = parser.parse_args(argv)
    try:
        if args.non_rollback_only:
            result = diagnose_synthetic_grouped_nonrollback_transaction(args.output_dir)
        else:
            result = diagnose_synthetic_grouped_transaction(args.output_dir)
    except Exception as exc:
        print(
            "SAFETY STOP: SYNTHETIC GROUPED TRANSACTION NATIVE DIAGNOSTIC FAILED "
            f"({type(exc).__name__}): {exc}"
        )
        print("All generated XLSM candidates are synthetic only; freeze them for inspection.")
        return 2
    if args.non_rollback_only:
        print("SEVEN NON-ROLLBACK SYNTHETIC GROUPED CASES GREEN")
        print("Rollback case was NOT invoked: YES")
        print(f"EVIDENCE_MANIFEST={result['evidence_manifest']}")
        for key, path in result["outputs"].items():
            print(f"{key.upper()}_SYNTHETIC_XLSM={path}")
        return 0
    print("SYNTHETIC GROUPED PATIENT-PROGRAM NATIVE TRANSACTION GREEN")
    print("Single-group legacy mirror + MASTER readback: YES")
    print("Multi-group legacy clear + MASTER readback: YES")
    print("EFA same-weekday distinct-time roundtrip: YES")
    print("Mixed SLOT+CLEAR transaction + unaffected replacement partition: YES")
    print("CLEAR-then-SLOT same-treatment order rejected before writes: YES")
    print("Incoming slot checked against unchanged weekly treatment partitions: YES")
    print("Incoming slot checked against legacy-only PATIENT_PLANNER partitions: YES")
    print("Other synthetic patient rows unchanged: YES")
    print("Forced post-write failure restored all three projections: YES")
    print("Read-only disk reopen after rollback unchanged: YES")
    for key, path in result["outputs"].items():
        print(f"{key.upper()}_SYNTHETIC_XLSM={path}")
    print(f"EVIDENCE_MANIFEST={result['evidence_manifest']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
