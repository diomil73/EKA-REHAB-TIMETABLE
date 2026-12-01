from __future__ import annotations

import argparse
import hashlib
import sys
import tempfile
from pathlib import Path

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
from tools import diagnose_patient_program_transaction_synthetic_native as harness
from tools.inspect_patient_program_vba_readback import (
    _component_source,
    _inspect_workbook,
    canonical_source,
)


def _create_output_directory(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=False)
    return path


def _report_source(label: str, actual: str, expected: str) -> bool:
    actual_text = canonical_source(actual)
    expected_text = canonical_source(expected)
    actual_hash = hashlib.sha256(actual_text.encode("utf-8")).hexdigest()
    expected_hash = hashlib.sha256(expected_text.encode("utf-8")).hexdigest()
    matches = actual_text == expected_text
    print(f"{label}_SOURCE_MATCH={'YES' if matches else 'NO'}")
    print(f"{label}_EXPECTED_SHA256={expected_hash}")
    print(f"{label}_ACTUAL_SHA256={actual_hash}")
    if not matches:
        expected_lines = expected_text.split("\n")
        actual_lines = actual_text.split("\n")
        for index, (expected_line, actual_line) in enumerate(
            zip(expected_lines, actual_lines), start=1
        ):
            if expected_line != actual_line:
                print(f"{label}_FIRST_DIFFERENCE_LINE={index}")
                print(f"{label}_EXPECTED_LINE={expected_line!r}")
                print(f"{label}_ACTUAL_LINE={actual_line!r}")
                break
        if len(expected_lines) != len(actual_lines):
            print(f"{label}_EXPECTED_LINES={len(expected_lines)}")
            print(f"{label}_ACTUAL_LINES={len(actual_lines)}")
    return matches


def diagnose(output_dir: Path) -> int:
    if sys.platform != "win32":
        print("SAFETY STOP: Windows + native Excel required")
        return 2

    try:
        output = _create_output_directory(output_dir)
    except FileExistsError:
        print(f"SAFETY STOP: Output directory already exists: {output_dir}")
        return 2

    workbook_path = output / "DIOMIL_VBA_SOURCE_READBACK_SMOKE.xlsm"
    app = None
    workbook = None
    before_save_matches = False
    try:
        with tempfile.TemporaryDirectory(prefix="diomil-vba-source-smoke-") as temp:
            source_xlsx = Path(temp) / "synthetic-source.xlsx"
            harness._build_synthetic_xlsx(source_xlsx)

            app = harness._excel_factory()
            app.Visible = False
            app.DisplayAlerts = False
            app.EnableEvents = False
            app.ScreenUpdating = False
            app.AutomationSecurity = 1

            workbook = app.Workbooks.Open(
                str(source_xlsx.resolve()),
                UpdateLinks=0,
                ReadOnly=False,
                AddToMru=False,
                IgnoreReadOnlyRecommended=True,
            )
            workbook.SaveAs(str(workbook_path.resolve()), FileFormat=52)
            if bool(workbook.ReadOnly):
                raise RuntimeError("Synthetic XLSM unexpectedly opened read-only")
            if int(workbook.VBProject.Protection) != 0:
                raise RuntimeError("Synthetic VBA project is protected")

            install_patient_program_master_render_module(workbook.VBProject)
            master_before_second_module = _component_source(
                workbook, MASTER_RENDER_MODULE_NAME
            )
            master_first_match = _report_source(
                "MASTER_AFTER_ITS_INSTALL",
                master_before_second_module,
                MASTER_RENDER_MODULE_CODE,
            )

            install_patient_program_transaction_module(workbook.VBProject)
            master_after_second_module = _component_source(
                workbook, MASTER_RENDER_MODULE_NAME
            )
            transaction_after_install = _component_source(
                workbook, PATIENT_PROGRAM_TRANSACTION_MODULE_NAME
            )
            master_second_match = _report_source(
                "MASTER_AFTER_TRANSACTION_INSTALL",
                master_after_second_module,
                MASTER_RENDER_MODULE_CODE,
            )
            transaction_match = _report_source(
                "TRANSACTION_AFTER_INSTALL",
                transaction_after_install,
                PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
            )
            before_save_matches = (
                master_first_match and master_second_match and transaction_match
            )

            workbook.Save()
            print("SYNTHETIC_XLSM_SAVE=COMPLETED")
            workbook.Close(SaveChanges=False)
            workbook = None
            app.Quit()
            app = None

        print("POST_SAVE_READBACK_BEGIN=YES")
        after_reopen_matches = _inspect_workbook(workbook_path, dump_dir=output)
        print(f"POST_SAVE_READBACK_MATCH={'YES' if after_reopen_matches else 'NO'}")
        print(f"BEFORE_SAVE_SOURCE_MATCH={'YES' if before_save_matches else 'NO'}")
        success = before_save_matches and after_reopen_matches
        print(f"NATIVE_SOURCE_READBACK_STATUS={'GREEN' if success else 'FAILED'}")
        print(f"SYNTHETIC_XLSM={workbook_path.resolve()}")
        return 0 if success else 2
    except Exception as exc:
        print(f"NATIVE_SOURCE_READBACK_FAILED={type(exc).__name__}: {exc}")
        print("PRESERVE_ALL_GENERATED_SYNTHETIC_OUTPUTS=YES")
        return 2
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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Install both DIOMIL VBA modules in a fresh synthetic XLSM and verify exact readback"
    )
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    return diagnose(args.output_dir)


if __name__ == "__main__":
    raise SystemExit(main())
