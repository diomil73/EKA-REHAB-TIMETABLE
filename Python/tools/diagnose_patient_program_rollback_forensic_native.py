"""Capture the in-memory state of one synthetic grouped-transaction rollback failure.

This diagnostic runs only the forced post-MASTER-write rollback case. It never
opens a patient-care workbook and never invokes the eight-case transaction suite.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import tempfile
import traceback

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from tools.diagnose_patient_program_transaction_synthetic_native import (
    PATIENT_ID,
    ROLLBACK_RENDERER_CODE,
    SyntheticPatientProgramNativeError,
    _build_synthetic_xlsx,
    _install_diagnostic_error_capture,
    _new_macro_enabled_fixture,
    _response,
    _invoke_with_captured_vba_error,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
)
from tools.diagnose_patient_program_transaction_synthetic_native import PATIENT_PROGRAM_TRANSACTION_MODULE_CODE


def _read_property(target, name: str) -> dict[str, str]:
    try:
        value = getattr(target, name)
        return {"status": "OK", "repr": repr(value), "type": type(value).__name__}
    except Exception as exc:
        return {"status": "ERROR", "error_type": type(exc).__name__, "error": str(exc)}


def _capture_cell(worksheet, address: str) -> dict[str, object]:
    cell = worksheet.Range(address)
    return {
        "sheet": str(worksheet.Name),
        "address": address,
        "properties": {
            name: _read_property(cell, name)
            for name in ("Value", "Value2", "Text", "Formula", "NumberFormat")
        },
    }



def _install_rollback_trace_channel(workbook) -> None:
    """Instrument only the disposable workbook's transaction-module copy."""
    trace = workbook.Worksheets.Add()
    trace.Name = "ROLLBACK_TRACE"
    trace.Range("A1").Value = "DIOMIL_ROLLBACK_TRACE_V1"
    component = workbook.VBProject.VBComponents(PATIENT_PROGRAM_TRANSACTION_MODULE_NAME)
    module = component.CodeModule
    source = module.Lines(1, int(module.CountOfLines))
    # CodeModule.Lines may return CR-only separators; normalize before anchors.
    source = source.replace("\r\n", "\n").replace("\r", "\n")
    actual_lines = source.splitlines()
    expected_lines = PATIENT_PROGRAM_TRANSACTION_MODULE_CODE.splitlines()
    # Excel CodeModule.Lines may expose one or more terminal blank lines.
    # Ignore trailing blank-line representation only; preserve exact content
    # and ordering of every non-terminal source line.
    while actual_lines and not actual_lines[-1].strip():
        actual_lines.pop()
    while expected_lines and not expected_lines[-1].strip():
        expected_lines.pop()
    if actual_lines != expected_lines:
        first_difference = next(
            (
                index + 1
                for index, (actual, expected) in enumerate(
                    zip(actual_lines, expected_lines)
                )
                if actual != expected
            ),
            min(len(actual_lines), len(expected_lines)) + 1,
        )
        raise SyntheticPatientProgramNativeError(
            "Installed transaction source differs from reviewed source after "
            f"line-ending normalization; actual_lines={len(actual_lines)}; "
            f"expected_lines={len(expected_lines)}; "
            f"first_difference_line={first_difference}"
        )

    replacements = [
        ("TransactionError:\n    errorText = Err.Description",
         'TransactionError:\n    errorText = Err.Description\n    ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A2").Value = "HANDLER_ENTERED"\n    ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("B2").Value = errorText'),
        ("TxRestoreSnapshot planner, plannerSnapshot",
         'TxRestoreSnapshot planner, plannerSnapshot\n        ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A3").Value = "PLANNER_RESTORE_ATTEMPTED"'),
        ("TxRestoreSnapshot weekly, weeklySnapshot",
         'TxRestoreSnapshot weekly, weeklySnapshot\n        ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A4").Value = "WEEKLY_RESTORE_ATTEMPTED"'),
        ("TxRestoreSnapshot master, masterSnapshot",
         'TxRestoreSnapshot master, masterSnapshot\n        ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A5").Value = "MASTER_RESTORE_ATTEMPTED"'),
        ("TxVerifySnapshot planner, plannerSnapshot",
         'TxVerifySnapshot planner, plannerSnapshot\n        ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A6").Value = "PLANNER_VERIFY_ATTEMPTED"'),
        ("TxVerifySnapshot weekly, weeklySnapshot",
         'TxVerifySnapshot weekly, weeklySnapshot\n        ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A7").Value = "WEEKLY_VERIFY_ATTEMPTED"'),
        ("TxVerifySnapshot master, masterSnapshot",
         'TxVerifySnapshot master, masterSnapshot\n        ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A8").Value = "MASTER_VERIFY_ATTEMPTED"'),
    ]
    for old, new in replacements:
        if source.count(old) != 1:
            raise SyntheticPatientProgramNativeError("Rollback trace anchor mismatch: " + old.splitlines()[0])
        source = source.replace(old, new, 1)

    start = source.rfind("    If commitComplete Then")
    end = source.find("\nEnd Sub", start)
    if start < 0 or end < 0:
        raise SyntheticPatientProgramNativeError("Rollback trace final-handler anchor not found")
    final_handler = source[start:end]
    if "vbObjectError + 3023" not in final_handler or "vbObjectError + 2993" not in final_handler:
        raise SyntheticPatientProgramNativeError("Rollback trace final-handler contract mismatch")
    diagnostic_exit = (
        '    ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("B3").Value = rollbackFailure\n'
        '    ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("B4").Value = cleanupFailure\n'
        '    ThisWorkbook.Worksheets("ROLLBACK_TRACE").Range("A9").Value = "HANDLER_COMPLETED"\n'
        '    Exit Sub'
    )
    source = source[:start] + diagnostic_exit + source[end:]
    module.DeleteLines(1, int(module.CountOfLines))
    module.AddFromString(source)
    workbook.Save()

def diagnose_rollback_forensic(output_dir: Path) -> dict[str, object]:
    output_dir = Path(output_dir)
    if output_dir.exists():
        raise SyntheticPatientProgramNativeError(
            f"Forensic output directory already exists; no overwrite: {output_dir}"
        )
    output_dir.mkdir(parents=True, exist_ok=False)

    workbook_path = output_dir / "DIOMIL_SYNTH_ROLLBACK_FORENSIC.xlsm"
    report_path = output_dir / "DIOMIL_SYNTH_ROLLBACK_FORENSIC.json"
    if workbook_path.exists() or report_path.exists():
        raise SyntheticPatientProgramNativeError("Forensic output collision; no overwrite")

    report: dict[str, object] = {
        "diagnostic": "single synthetic forced post-MASTER-write rollback",
        "patient_id": PATIENT_ID,
        "renderer_source": ROLLBACK_RENDERER_CODE,
        "workbook_path": str(workbook_path),
        "report_path": str(report_path),
        "execution": "NOT_STARTED",
        "stage": "initializing",
        "stage_history": [],
    }

    def mark(stage: str) -> None:
        report["stage"] = stage
        report["stage_history"].append(stage)

    app = workbook = None
    try:
        with tempfile.TemporaryDirectory(prefix="diomil-rollback-forensic-") as temp:
            source = Path(temp) / "synthetic-source.xlsx"
            mark("build synthetic XLSX")
            _build_synthetic_xlsx(source)

            mark("create Excel fixture, install rollback renderer and transaction module")
            app, workbook = _new_macro_enabled_fixture(
                source, workbook_path, rollback=True
            )

            mark("configure Excel automation and install error-capture wrapper")
            app.AutomationSecurity = 1
            app.EnableEvents = False
            _install_rollback_trace_channel(workbook)
            _install_diagnostic_error_capture(workbook)

            report["execution"] = "ROLLBACK_ONLY_INVOKED"
            report["application_enable_events_before"] = _read_property(
                app, "EnableEvents"
            )
            response = _response(multi_group=False)

            mark("invoke one rollback-only VBA transaction")
            captured = _invoke_with_captured_vba_error(app, workbook, response)
            report["vba_error_capture"] = captured
            trace = workbook.Worksheets("ROLLBACK_TRACE")
            report["rollback_trace"] = {
                "handler_entered": _read_property(trace.Range("A2"), "Value"),
                "original_error": _read_property(trace.Range("B2"), "Value"),
                "planner_restore": _read_property(trace.Range("A3"), "Value"),
                "weekly_restore": _read_property(trace.Range("A4"), "Value"),
                "master_restore": _read_property(trace.Range("A5"), "Value"),
                "planner_verify": _read_property(trace.Range("A6"), "Value"),
                "weekly_verify": _read_property(trace.Range("A7"), "Value"),
                "master_verify": _read_property(trace.Range("A8"), "Value"),
                "rollback_failure": _read_property(trace.Range("B3"), "Value"),
                "cleanup_failure": _read_property(trace.Range("B4"), "Value"),
                "handler_completed": _read_property(trace.Range("A9"), "Value"),
            }
            if str(trace.Range("A9").Value) != "HANDLER_COMPLETED":
                raise SyntheticPatientProgramNativeError(
                    "Diagnostic transaction handler did not complete; inspect rollback trace"
                )
            report["vba_error_capture"] = "DIAGNOSTIC_HANDLER_COMPLETED"
            report["vba_error_number"] = "SYNTHETIC_RENDERER_ERROR"
            report["vba_error_description"] = str(trace.Range("B2").Value)
            report["workbook_saved_before_forensic_save"] = _read_property(
                workbook, "Saved"
            )
            report["application_enable_events_after"] = _read_property(
                app, "EnableEvents"
            )

            mark("read forensic worksheet references")
            sheets = {
                "PATIENT_PLANNER": workbook.Worksheets("PATIENT_PLANNER"),
                "PROGRAM_WEEKLY_SLOTS": workbook.Worksheets("PROGRAM_WEEKLY_SLOTS"),
                "MASTER_SCHEDULE": workbook.Worksheets("MASTER_SCHEDULE"),
            }

            mark("capture raw COM cell properties")
            report["cells"] = {
                "PATIENT_PLANNER": [
                    _capture_cell(sheets["PATIENT_PLANNER"], address)
                    for address in ("B2", "C2", "D2")
                ],
                "PROGRAM_WEEKLY_SLOTS": [
                    _capture_cell(sheets["PROGRAM_WEEKLY_SLOTS"], address)
                    for address in (
                        "A2", "B2", "C2", "D2", "E2", "F2",
                        "A3", "D3", "A4", "D4",
                    )
                ],
                "MASTER_SCHEDULE": [
                    _capture_cell(sheets["MASTER_SCHEDULE"], address)
                    for address in ("D2", "L2")
                ],
            }

            mark("save synthetic in-memory forensic workbook")
            workbook.Save()
            report["forensic_workbook_save"] = "COMPLETED"
            report["workbook_saved_after_forensic_save"] = _read_property(
                workbook, "Saved"
            )
            report["forensic_capture"] = "COMPLETED"

    except Exception as exc:
        # Capture the disposable workbook's in-memory trace BEFORE finally closes
        # it with SaveChanges=False. This is essential when Excel raises a COM
        # exception from Application.Run after the injected VBA failure.
        if workbook is not None:
            try:
                trace = workbook.Worksheets("ROLLBACK_TRACE")
                report["rollback_trace_at_exception"] = {
                    "handler_entered": _read_property(trace.Range("A2"), "Value"),
                    "original_error": _read_property(trace.Range("B2"), "Value"),
                    "planner_restore": _read_property(trace.Range("A3"), "Value"),
                    "weekly_restore": _read_property(trace.Range("A4"), "Value"),
                    "master_restore": _read_property(trace.Range("A5"), "Value"),
                    "planner_verify": _read_property(trace.Range("A6"), "Value"),
                    "weekly_verify": _read_property(trace.Range("A7"), "Value"),
                    "master_verify": _read_property(trace.Range("A8"), "Value"),
                    "rollback_failure": _read_property(trace.Range("B3"), "Value"),
                    "cleanup_failure": _read_property(trace.Range("B4"), "Value"),
                    "handler_completed": _read_property(trace.Range("A9"), "Value"),
                }
            except Exception as trace_exc:
                report["rollback_trace_capture_error"] = (
                    f"{type(trace_exc).__name__}: {trace_exc}"
                )
            try:
                sheets = {
                    "PATIENT_PLANNER": workbook.Worksheets("PATIENT_PLANNER"),
                    "PROGRAM_WEEKLY_SLOTS": workbook.Worksheets("PROGRAM_WEEKLY_SLOTS"),
                    "MASTER_SCHEDULE": workbook.Worksheets("MASTER_SCHEDULE"),
                }
                report["cells_at_exception"] = {
                    "PATIENT_PLANNER": [
                        _capture_cell(sheets["PATIENT_PLANNER"], address)
                        for address in ("B2", "C2", "D2")
                    ],
                    "PROGRAM_WEEKLY_SLOTS": [
                        _capture_cell(sheets["PROGRAM_WEEKLY_SLOTS"], address)
                        for address in (
                            "A2", "B2", "C2", "D2", "E2", "F2",
                            "A3", "D3", "A4", "D4",
                        )
                    ],
                    "MASTER_SCHEDULE": [
                        _capture_cell(sheets["MASTER_SCHEDULE"], address)
                        for address in ("D2", "L2")
                    ],
                }
            except Exception as cell_exc:
                report["cell_capture_error"] = (
                    f"{type(cell_exc).__name__}: {cell_exc}"
                )
            try:
                workbook.Save()
                report["exception_workbook_save"] = "COMPLETED"
            except Exception as save_exc:
                report["exception_workbook_save"] = (
                    f"FAILED: {type(save_exc).__name__}: {save_exc}"
                )

        report["exception_type"] = type(exc).__name__
        report["exception_repr"] = repr(exc)
        report["exception_args_repr"] = repr(getattr(exc, "args", None))
        report["exception_traceback"] = traceback.format_exc()
        report["forensic_capture"] = "FAILED"
        report["workbook_exists_at_failure"] = workbook_path.exists()
        report["workbook_size_at_failure"] = (
            workbook_path.stat().st_size if workbook_path.exists() else None
        )
        report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        raise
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

    report["forensic_report_save"] = "COMPLETED"
    report_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Capture one synthetic rollback failure in memory; no success/rejection suite"
    )
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        report = diagnose_rollback_forensic(args.output_dir)
    except Exception as exc:
        print(
            "SAFETY STOP: SYNTHETIC ROLLBACK FORENSIC FAILED "
            f"({type(exc).__name__}): {exc}"
        )
        print(f"FORENSIC_STAGE_REPORT={args.output_dir / 'DIOMIL_SYNTH_ROLLBACK_FORENSIC.json'}")
        print("Preserve every generated forensic output; do not retry automatically.")
        return 2
    print("SYNTHETIC_ROLLBACK_FORENSIC=COMPLETED")
    print(f"VBA_ERROR_NUMBER={report['vba_error_number']}")
    print(f"VBA_ERROR_DESCRIPTION={report['vba_error_description']}")
    print(f"FORENSIC_WORKBOOK={report['workbook_path']}")
    print(f"FORENSIC_REPORT={report['report_path']}")
    print("ROLLBACK_ONLY_CASES_EXECUTED=1")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
