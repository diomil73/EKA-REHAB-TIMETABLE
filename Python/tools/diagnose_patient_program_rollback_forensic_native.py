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
)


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
            _install_diagnostic_error_capture(workbook)

            report["execution"] = "ROLLBACK_ONLY_INVOKED"
            report["application_enable_events_before"] = _read_property(
                app, "EnableEvents"
            )
            response = _response(multi_group=False)

            mark("invoke one rollback-only VBA transaction")
            captured = _invoke_with_captured_vba_error(app, workbook, response)
            report["vba_error_capture"] = captured
            if captured == "NO_ERROR":
                raise SyntheticPatientProgramNativeError(
                    "Injected renderer failure did not produce a VBA error"
                )

            if "\t" in captured:
                error_number, error_description = captured.split("\t", 1)
            else:
                error_number, error_description = "", captured
            report["vba_error_number"] = error_number
            report["vba_error_description"] = error_description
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
