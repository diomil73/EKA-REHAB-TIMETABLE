"""Native Excel acceptance probe for THERAPIST_DAILY ledger-control ownership.

Uses only a newly-created fictional XLSM and the production modDailyChangeLedger
source. It checks empty-ledger no-op behavior, selective control replacement,
foreign-control preservation, program-cell preservation, and save/reopen.
No existing workbook, Apply, Restore, or production data is accessed.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_change_ledger_in_place_vba import (  # noqa: E402
    MODULE_NAME,
    VBA_CODE,
)
from rehab_excel.daily_restore_in_session_vba import (  # noqa: E402
    build_in_session_modern_ledger_vba,
)

EFFECTIVE_VBA_CODE = build_in_session_modern_ledger_vba(VBA_CODE)


def _new_output(path: Path) -> Path:
    path = path.resolve()
    path.mkdir(parents=True, exist_ok=False)
    return path


def _shape_names(ws) -> tuple[str, ...]:
    return tuple(sorted(str(ws.Shapes.Item(i).Name) for i in range(1, int(ws.Shapes.Count) + 1)))


def _shape_action(ws, name: str) -> str:
    return str(ws.Shapes.Item(name).OnAction or "")
def _shape_details(ws) -> dict[str, dict[str, object]]:
    details = {}
    for index in range(1, int(ws.Shapes.Count) + 1):
        shape = ws.Shapes.Item(index)
        item = {
            "type": int(shape.Type),
            "on_action": str(shape.OnAction or ""),
            "top_left_cell": str(shape.TopLeftCell.Address),
            "top_left_row": int(shape.TopLeftCell.Row),
            "left": float(shape.Left),
            "top": float(shape.Top),
        }
        try:
            item["form_control_type"] = int(shape.FormControlType)
        except Exception:
            item["form_control_type"] = None
        details[str(shape.Name)] = item
    return details



def _add_button(ws, name: str, action: str, left: float, top: float):
    shape = ws.Shapes.AddFormControl(0, left, top, 110, 22)
    shape.Name = name
    shape.OnAction = action
    shape.TextFrame.Characters().Text = name
    return shape


def _add_checkbox(ws, name: str, left: float, top: float):
    shape = ws.Shapes.AddFormControl(1, left, top, 16, 16)
    shape.Name = name
    return shape


def _canonical_vba_source(source: str) -> str:
    """Normalize VBA identifier casing while preserving strings and comments."""
    source = source.replace("\r\n", "\n").replace("\r", "\n")
    normalized_lines = []
    for line in source.split("\n"):
        out = []
        index = 0
        in_string = False
        while index < len(line):
            char = line[index]
            if in_string:
                out.append(char)
                if char == '"':
                    if index + 1 < len(line) and line[index + 1] == '"':
                        out.append('"')
                        index += 2
                        continue
                    in_string = False
                index += 1
                continue
            if char == "'":
                out.append(line[index:])
                break
            if char == '"':
                in_string = True
                out.append(char)
            else:
                out.append(char.casefold())
            index += 1
        normalized_lines.append("".join(out))
    return "\n".join(normalized_lines).rstrip("\n")


def _compare_vba_source(expected: str, actual: str) -> dict[str, object]:
    expected_text = _canonical_vba_source(expected)
    actual_text = _canonical_vba_source(actual)
    expected_lines = expected_text.split("\n") if expected_text else []
    actual_lines = actual_text.split("\n") if actual_text else []
    result: dict[str, object] = {
        "matches": expected_text == actual_text,
        "expected_lines": expected_lines,
        "actual_lines": actual_lines,
        "expected_sha256": hashlib.sha256(expected_text.encode("utf-8")).hexdigest(),
        "actual_sha256": hashlib.sha256(actual_text.encode("utf-8")).hexdigest(),
    }
    if result["matches"]:
        return result
    for line_no in range(max(len(expected_lines), len(actual_lines))):
        expected_line = expected_lines[line_no] if line_no < len(expected_lines) else None
        actual_line = actual_lines[line_no] if line_no < len(actual_lines) else None
        if expected_line == actual_line:
            continue
        result["first_difference_line"] = line_no + 1
        result["expected_line"] = expected_line
        result["actual_line"] = actual_line
        break
    return result

def _add_module(workbook) -> None:
    if int(workbook.VBProject.Protection) != 0:
        raise RuntimeError("Synthetic VBA project is protected")
    component = workbook.VBProject.VBComponents.Add(1)
    component.Name = MODULE_NAME
    component.CodeModule.AddFromString(EFFECTIVE_VBA_CODE)
    actual = str(component.CodeModule.Lines(1, int(component.CodeModule.CountOfLines)))
    comparison = _compare_vba_source(EFFECTIVE_VBA_CODE, actual)
    print(f"LEDGER_SOURCE_MATCH={'YES' if comparison['matches'] else 'NO'}")
    print(f"LEDGER_EXPECTED_LINES={len(comparison['expected_lines'])}")
    print(f"LEDGER_ACTUAL_LINES={len(comparison['actual_lines'])}")
    print(f"LEDGER_EXPECTED_SHA256={comparison['expected_sha256']}")
    print(f"LEDGER_ACTUAL_SHA256={comparison['actual_sha256']}")
    if not comparison["matches"]:
        for key in (
            "first_difference_line", "first_difference_column",
            "expected_character", "actual_character",
            "expected_line", "actual_line",
        ):
            if key in comparison:
                print(f"LEDGER_{key.upper()}={comparison[key]!r}")
        raise RuntimeError("Installed ledger VBA source readback mismatch")


def _make_workbook(excel, path: Path):
    wb = excel.Workbooks.Add()
    while int(wb.Worksheets.Count) > 1:
        wb.Worksheets.Item(int(wb.Worksheets.Count)).Delete
    daily = wb.Worksheets.Item(1)
    daily.Name = "THERAPIST_DAILY"
    ledger = wb.Worksheets.Add(After=daily)
    ledger.Name = "DAILY_CHANGE_LEDGER"

    # Fictional operational schedule sentinels, outside the panel rows.
    daily.Range("A10").Value2 = "FICTIONAL THERAPIST SCHEDULE"
    daily.Range("D10").Value2 = "PROGRAM CELL MUST SURVIVE"
    daily.Range("H10").Value2 = "OUTSIDE PANEL SENTINEL"
    daily.Range("A15").Value2 = "Αλλαγές ημέρας"
    daily.Range("A16:G16").Value = (("✓", "Ασθενής / Θεραπευτής", "Από", "Προς", "Αιτία", "Κατάσταση", "Ενέργεια"),)
    daily.Range("B17").Value2 = "FICTIONAL PATIENT"
    daily.Range("C17").Value2 = "FROM"
    daily.Range("D17").Value2 = "TO"
    daily.Range("E17").Value2 = "REASON"
    daily.Range("F17").Value2 = "Ενεργή αλλαγή"
    daily.Range("G17").Value2 = "Επαναφορά"

    # Existing ledger-owned controls that should be replaced on non-empty refresh.
    _add_checkbox(daily, "ekaLedger_Select_2", 10, 300)
    _add_button(daily, "ekaLedger_Restore_2", "RestoreDailyChangeRow", 30, 300)
    _add_button(daily, "ekaLedger_RestoreSelected", "RestoreSelectedDailyChanges", 150, 300)
    _add_button(daily, "ekaLedger_RestoreAll", "RestoreAllDailyChanges", 270, 300)

    # Foreign controls, including misleading names that share the prefix.
    _add_button(daily, "ekaLedger_Restore_999", "ForeignActionMustSurvive", 390, 300)
    _add_button(daily, "external_program_button", "ExternalProgramAction", 510, 300)
    _add_checkbox(daily, "ekaLedger_Select_foreign", 630, 300)
    foreign_shape = daily.Shapes.AddShape(1, 750, 300, 30, 20)
    foreign_shape.Name = "ekaLedger_Restore_998"

    # Header only means empty ledger. A later phase fills row 2.
    headers = (
        "ChangeID", "Date", "ChangeType", "SubjectID", "Subject", "FromText",
        "ToText", "Reason", "SourceRow", "Status", "RestoredAt", "DisplayRow",
    )
    for col, value in enumerate(headers, 1):
        ledger.Cells(1, col).Value2 = value

    _add_module(wb)
    wb.SaveAs(str(path), FileFormat=52)
    return wb, daily, ledger


def diagnose(output_dir: Path) -> int:
    if sys.platform != "win32":
        print("SAFETY STOP: Windows + native Excel required")
        return 2
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        print("SAFETY STOP: pywin32 is required")
        return 2

    output = _new_output(output_dir)
    workbook_path = output / "FICTIONAL_THERAPIST_DAILY_LEDGER.xlsm"
    excel = workbook = reopened = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 1

        workbook, daily, ledger = _make_workbook(excel, workbook_path)
        schema_marker = str(
            excel.Run(f"'{workbook.Name}'!DailyChangeLedgerSchemaVersion")
        ).strip()
        print(f"LEDGER_SCHEMA_MARKER={schema_marker}")
        if schema_marker != "MODERN_A_L":
            raise RuntimeError(
                f"Synthetic ledger VBA schema marker mismatch: {schema_marker!r}"
            )
        initial_shapes = _shape_names(daily)
        initial_panel = str(daily.Range("A15").Value2)
        initial_program = {
            "A10": str(daily.Range("A10").Value2),
            "D10": str(daily.Range("D10").Value2),
            "H10": str(daily.Range("H10").Value2),
        }

        # Empty ledger must be a strict no-op, including controls and old panel.
        excel.Run(f"'{workbook.Name}'!RefreshDailyChangeLedgerView")
        empty_ledger = {
            "shapes_unchanged": _shape_names(daily) == initial_shapes,
            "panel_title_unchanged": str(daily.Range("A15").Value2) == initial_panel,
            "program_cells_unchanged": all(
                str(daily.Range(cell).Value2) == value
                for cell, value in initial_program.items()
            ),
        }

        # Populate one fictional active change, then run the production renderer.
        values = (
            "fictional-change-001", "2026-12-06", "patient_absence",
            "FICTIONAL-PATIENT-01", "FICTIONAL PATIENT", "08:00",
            "09:00", "synthetic reason", 23, "ACTIVE", "", 17,
        )
        for col, value in enumerate(values, 1):
            ledger.Cells(2, col).Value2 = value

        excel.Run(f"'{workbook.Name}'!RefreshDailyChangeLedgerView")
        names_after_refresh = _shape_names(daily)
        details_after_refresh = _shape_details(daily)
        panel_cells_after_refresh = {
            f"A{row}": str(daily.Range(f"A{row}").Value2 or "")
            for row in range(10, 27)
        }
        populated = {
            "foreign_wrong_action_button_preserved": "ekaLedger_Restore_999" in names_after_refresh
                and _shape_action(daily, "ekaLedger_Restore_999") == "ForeignActionMustSurvive",
            "foreign_external_button_preserved": "external_program_button" in names_after_refresh
                and _shape_action(daily, "external_program_button") == "ExternalProgramAction",
            "foreign_non_numeric_checkbox_preserved": "ekaLedger_Select_foreign" in names_after_refresh,
            "foreign_non_control_shape_preserved": "ekaLedger_Restore_998" in names_after_refresh,
            "owned_controls_repositioned": (
                int(details_after_refresh["ekaLedger_Select_2"]["top_left_row"]) == 23
                and int(details_after_refresh["ekaLedger_Restore_2"]["top_left_row"]) == 23
                and int(details_after_refresh["ekaLedger_RestoreSelected"]["top_left_row"]) == 25
                and int(details_after_refresh["ekaLedger_RestoreAll"]["top_left_row"]) == 25
            ),
            "new_owned_checkbox_created": any(
                name.startswith("ekaLedger_Select_") and name != "ekaLedger_Select_foreign"
                for name in names_after_refresh
            ),
            "new_owned_row_button_created": any(
                name.startswith("ekaLedger_Restore_")
                and name not in ("ekaLedger_Restore_999", "ekaLedger_Restore_998")
                for name in names_after_refresh
            ),
            "new_bulk_buttons_created": (
                "ekaLedger_RestoreSelected" in names_after_refresh
                and "ekaLedger_RestoreAll" in names_after_refresh
            ),
            "program_cells_unchanged": all(
                str(daily.Range(cell).Value2) == value
                for cell, value in initial_program.items()
            ),
            "old_panel_cleared_and_rebuilt": (
                str(daily.Range("A15").Value2 or "") == ""
                and "Αλλαγές ημέρας" in panel_cells_after_refresh.values()
            ),
        }

        workbook.Save()
        workbook.Close(SaveChanges=False)
        workbook = None
        excel.Quit()
        excel = None

        # Reopen the generated XLSM read-only and verify durable state.
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3
        reopened = excel.Workbooks.Open(str(workbook_path), UpdateLinks=0, ReadOnly=True)
        daily2 = reopened.Worksheets("THERAPIST_DAILY")
        names_after_reopen = _shape_names(daily2)
        after_reopen = {
            "foreign_controls_persisted": (
                "ekaLedger_Restore_999" in names_after_reopen
                and "external_program_button" in names_after_reopen
                and "ekaLedger_Select_foreign" in names_after_reopen
                and "ekaLedger_Restore_998" in names_after_reopen
            ),
            "new_owned_controls_persisted": (
                "ekaLedger_RestoreSelected" in names_after_reopen
                and "ekaLedger_RestoreAll" in names_after_reopen
            ),
            "program_cells_persisted": (
                str(daily2.Range("A10").Value2) == initial_program["A10"]
                and str(daily2.Range("D10").Value2) == initial_program["D10"]
                and str(daily2.Range("H10").Value2) == initial_program["H10"]
            ),
            "panel_persisted": any(
    str(daily2.Range(f"A{row}").Value2 or "") == "Αλλαγές ημέρας"
    for row in range(10, 27)
),
"panel_cells_after_reopen": {
    f"A{row}": str(daily2.Range(f"A{row}").Value2 or "")
    for row in range(10, 27)
},
            "vba_project_persisted": bool(reopened.HasVBProject),
        }

        passed = all(empty_ledger.values()) and all(populated.values()) and all(after_reopen.values())
        result = {
            "scope": "SYNTHETIC_THERAPIST_DAILY_LEDGER_CONTROL_OWNERSHIP",
            "passed": passed,
            "empty_ledger_noop": empty_ledger,
            "populated_ledger_refresh": populated,
            "after_save_close_reopen": after_reopen,
            "initial_shapes": initial_shapes,
            "shapes_after_refresh": names_after_refresh,
"shape_details_after_refresh": details_after_refresh,
"panel_cells_after_refresh": panel_cells_after_refresh,
        }
        (output / "FICTIONAL_THERAPIST_DAILY_LEDGER_RESULT.json").write_text(
            json.dumps(result, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("THERAPIST_DAILY_LEDGER_NATIVE=" + ("GREEN" if passed else "RED"))
        print("EMPTY_LEDGER_NOOP=" + ("YES" if all(empty_ledger.values()) else "NO"))
        print("FOREIGN_CONTROLS_PRESERVED=" + ("YES" if all(
            populated[key] for key in (
                "foreign_wrong_action_button_preserved",
                "foreign_external_button_preserved",
                "foreign_non_numeric_checkbox_preserved",
                "foreign_non_control_shape_preserved",
            )
        ) else "NO"))
        print("PROGRAM_CELLS_PRESERVED=" + ("YES" if populated["program_cells_unchanged"] else "NO"))
        print("SAVE_CLOSE_REOPEN=" + ("YES" if all(after_reopen.values()) else "NO"))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print(f"SYNTHETIC_OUTPUT={workbook_path}")
        return 0 if passed else 2
    finally:
        if reopened is not None:
            try:
                reopened.Close(SaveChanges=False)
            except Exception:
                pass
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        return diagnose(args.output_dir)
    except Exception as exc:
        print(f"SAFETY STOP: THERAPIST_DAILY native diagnostic failed ({type(exc).__name__}): {exc}")
        print("PRESERVE_ALL_GENERATED_SYNTHETIC_OUTPUTS=YES")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
