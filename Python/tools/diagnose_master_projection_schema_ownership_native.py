"""Native Excel ownership test for MASTER projection writer (11/13-column schemas).

Uses only two newly-created fictional XLSX fixtures and isolated Excel instances.
Verifies that out-of-schema N:P cells at both active and trailing rows survive
projection refresh, while in-schema projection formulas are rebuilt correctly.
No existing workbook, macro-enabled workbook, Restore, or Apply is used.
"""
from __future__ import annotations

import argparse
import json
from hashlib import sha256
from pathlib import Path
import shutil
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.master_projection import build_master_projection  # noqa: E402
from rehab_excel.master_projection_writer import Win32ComMasterProjectionBackend  # noqa: E402


def _digest(path: Path) -> str:
    return sha256(path.read_bytes()).hexdigest()


def _make_fixture(path: Path, *, expanded: bool) -> None:
    wb = Workbook()
    try:
        patients = wb.active
        patients.title = "PATIENTS"
        patients.append(("PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση", "PatientType"))
        patients.append((990001, "A01", "ΣΥΝΘΕΤΙΚΟΣ ΑΣΘΕΝΗΣ", "Ν", "παρών", "Εσωτερικός"))

        settings = wb.create_sheet("SETTINGS")
        settings["H1"] = "ROOMS"
        settings["H2"] = "A01"

        planner = wb.create_sheet("PATIENT_PLANNER")
        planner.append(("PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση"))
        planner["A2"] = 990001
        if expanded:
            planner["X1"] = "Ψυχ_Ώρα"
            planner["Y1"] = "Ψυχ_Ημέρες"
            planner["Z1"] = "Ψυχ_Ψυχολόγος"
            planner["X2"] = 0.6875
            planner["Y2"] = "ΔΕ, ΠΕ"
            planner["Z2"] = "ΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ"

        master = wb.create_sheet("MASTER_SCHEDULE")
        master["B1"] = "Θάλαμος"
        master["C1"] = "Ασθενής"
        if expanded:
            master["K1"] = "ΨΥΧΟΛΟΓΟΙ"
            master["L1"] = "ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ"
            master["M1"] = "Κατάσταση"
            master["M2"] = "=PATIENT_PLANNER!E2"
        else:
            master["K1"] = "Κατάσταση"
            master["K2"] = "=PATIENT_PLANNER!E2"
        master["B2"] = "=PATIENT_PLANNER!B2"
        master["C2"] = "=PATIENT_PLANNER!C2"

        # Foreign/out-of-schema values deliberately overlap the row the writer
        # refreshes and extend far below it. They must never expand or be cleared.
        for cell, value in (
            ("N2", "FOREIGN N2 SENTINEL"),
            ("P2", "=7+8"),
            ("N20", "FOREIGN N20 SENTINEL"),
            ("P20", "FOREIGN P20 SENTINEL"),
        ):
            master[cell] = value
            master[cell].fill = PatternFill(fill_type="solid", fgColor="FFFF00")
            master[cell].number_format = "@"
        wb.save(path)
    finally:
        wb.close()


def _fill_signature(cell) -> dict[str, object]:
    fill = cell.fill
    color = fill.fgColor
    color_type = str(color.type) if color.type is not None else None
    # Excel may normalize the unused alpha byte of an RGB fill (00RRGGBB
    # to FFRRGGBB) on save. Compare the visible RGB channels, not alpha.
    if color_type == "rgb":
        raw_rgb = str(color.rgb) if color.rgb is not None else None
        color_value = raw_rgb[-6:].upper() if raw_rgb is not None else None
    elif color_type == "indexed":
        color_value = str(color.indexed) if color.indexed is not None else None
    elif color_type == "theme":
        color_value = str(color.theme) if color.theme is not None else None
    else:
        color_value = None
    return {
        "fill_type": str(fill.fill_type) if fill.fill_type is not None else None,
        "color_type": color_type,
        "color_value": color_value,
        "tint": str(color.tint) if color.tint is not None else None,
    }

def _run_schema(output_dir: Path, *, expanded: bool) -> dict[str, object]:
    suffix = "13COL" if expanded else "11COL"
    source = output_dir / f"FICTIONAL_MASTER_{suffix}_SOURCE.xlsx"
    target = output_dir / f"FICTIONAL_MASTER_{suffix}_NATIVE.xlsx"
    _make_fixture(source, expanded=expanded)
    source_hash = _digest(source)
    source_wb = load_workbook(source, data_only=False)
    try:
        source_foreign_n20_fill = _fill_signature(source_wb["MASTER_SCHEDULE"]["N20"])
    finally:
        source_wb.close()
    if target.exists():
        raise RuntimeError(f"Output already exists: {target}")

    projection = build_master_projection(source)
    if len(projection) != 1:
        raise RuntimeError(f"{suffix}: expected exactly one fictional projection row")

    shutil.copyfile(source, target)
    Win32ComMasterProjectionBackend().apply(target, projection)
    if _digest(source) != source_hash:
        raise RuntimeError(f"{suffix}: fictional source changed")

    wb = load_workbook(target, read_only=False, data_only=False)
    try:
        ws = wb["MASTER_SCHEDULE"]
        total_cols = 13 if expanded else 11
        expected_status = "=PATIENT_PLANNER!E2"
        result = {
            "schema_detected": total_cols,
            "projection_row": projection[0].target_row,
            "status_formula_rebuilt": ws.cell(projection[0].target_row, total_cols).value == expected_status,
            "foreign_n2_preserved": ws["N2"].value == "FOREIGN N2 SENTINEL",
            "foreign_p2_formula_preserved": ws["P2"].value == "=7+8",
            "foreign_n20_preserved": ws["N20"].value == "FOREIGN N20 SENTINEL",
            "foreign_p20_preserved": ws["P20"].value == "FOREIGN P20 SENTINEL",
            "foreign_n2_format_preserved": ws["N2"].number_format == "@",
            "foreign_p2_format_preserved": ws["P2"].number_format == "@",
            "foreign_n20_fill_preserved": _fill_signature(ws["N20"]) == source_foreign_n20_fill,
            "foreign_n20_fill_source": source_foreign_n20_fill,
            "foreign_n20_fill_after": _fill_signature(ws["N20"]),
        }
        if expanded:
            projected_row = projection[0].target_row
            result["psychology_expected"] = projection[0].psychology_display
            result["psychology_actual"] = ws.cell(projected_row, 11).value
            result["psychology_display_rebuilt"] = result["psychology_actual"] == (
                "16:30\nΔΕ, ΠΕ\nΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ"
            )
            result["afternoon_column_value"] = ws.cell(projected_row, 12).value
            result["afternoon_column_blank"] = result["afternoon_column_value"] in (None, "")
        else:
            result["legacy_schema_status_header_preserved"] = ws["K1"].value == "Κατάσταση"
        result["passed"] = all(value for key, value in result.items() if key not in ("schema_detected", "projection_row"))
        return result
    finally:
        wb.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    if sys.platform != "win32":
        print("SAFETY STOP: Windows + native Excel required")
        return 2
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        print("SAFETY STOP: pywin32 required")
        return 2
    output = args.output_dir.resolve()
    if output.exists():
        print(f"SAFETY STOP: output directory already exists: {output}")
        return 2
    output.mkdir(parents=True)
    try:
        eleven = _run_schema(output, expanded=False)
        thirteen = _run_schema(output, expanded=True)
        passed = bool(eleven["passed"] and thirteen["passed"])
        payload = {
            "scope": "SYNTHETIC_MASTER_PROJECTION_11_13_COLUMN_SCHEMA_OWNERSHIP",
            "passed": passed,
            "schema_11_columns": eleven,
            "schema_13_columns": thirteen,
            "existing_workbooks_opened": False,
            "macros_enabled": False,
            "restore_or_apply_invoked": False,
        }
        (output / "FICTIONAL_MASTER_SCHEMA_OWNERSHIP_RESULT.json").write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("MASTER_SCHEMA_OWNERSHIP_NATIVE=" + ("GREEN" if passed else "RED"))
        print("MASTER_11_COLUMN_SCHEMA=" + ("GREEN" if eleven["passed"] else "RED"))
        print("MASTER_13_COLUMN_SCHEMA=" + ("GREEN" if thirteen["passed"] else "RED"))
        print("OUT_OF_SCHEMA_N_P_SENTINELS_PRESERVED=" + (
            "YES" if all(
                case[key]
                for case in (eleven, thirteen)
                for key in (
                    "foreign_n2_preserved", "foreign_p2_formula_preserved",
                    "foreign_n20_preserved", "foreign_p20_preserved",
                    "foreign_n2_format_preserved", "foreign_p2_format_preserved",
                    "foreign_n20_fill_preserved",
                )
            ) else "NO"
        ))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("MACROS_ENABLED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print(f"NATIVE_OUTPUT={output}")
        return 0 if passed else 2
    except Exception as exc:
        print(f"SAFETY STOP: MASTER schema ownership native failed ({type(exc).__name__}): {exc}")
        print("PRESERVE_SYNTHETIC_OUTPUTS=YES")
        print(f"NATIVE_OUTPUT={output}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
