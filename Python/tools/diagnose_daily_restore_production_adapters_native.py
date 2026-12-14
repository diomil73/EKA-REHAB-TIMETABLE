"""Native Excel acceptance for the five production-specific Restore adapters.

Creates only fictional XLSM fixtures. It exercises the real in-session Python
bridge for one successful five-adapter commit, then injects a failure after
each adapter commit and verifies full rollback after Save/Close/ReadOnly-Reopen.
The VBA Restore gate remains closed; no Restore/Apply macro is invoked.
"""
from __future__ import annotations

import argparse
from datetime import date
import hashlib
import json
import re
from pathlib import Path
import shutil
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_change_ledger_in_place_vba import HEADERS as LEDGER_HEADERS  # noqa: E402
from rehab_excel.daily_restore_sheet_adapters import (  # noqa: E402
    DailyStatisticsRestoreAdapter,
)
from rehab_excel.daily_restore_transaction import (  # noqa: E402
    RESTORE_SHEET_ORDER,
    RestoreTransactionError,
    execute_restore_transaction,
)
from rehab_excel.daily_replacement_facts import (  # noqa: E402
    ACTIVE_STATUS,
    HEADERS as FACT_HEADERS,
    RESTORED_STATUS,
)
from rehab_excel.master_projection import MasterProjectionRow  # noqa: E402
from rehab_excel.master_projection_writer import (  # noqa: E402
    Win32ComMasterProjectionBackend,
)
from rehab_excel.daily_statistics_writer import REPORT_TITLE  # noqa: E402
from tools.diagnose_therapist_daily_ledger_controls_native import (  # noqa: E402
    EFFECTIVE_VBA_CODE,
    _make_workbook,
)
from tools import sync_daily_restore_transaction_in_session as in_session_bridge  # noqa: E402
from tools.sync_daily_restore_transaction_in_session import (  # noqa: E402
    build_adapters,
    build_transaction_inputs,
    load_transaction_manifest,
    run_in_session_restore,
)


REPLACEMENT_ID = "RID-SYNTH-RESTORE-001"
PATIENT_ID = "P-SYNTH-001"
RESTORE_DATE = "2026-12-13"
RESTORE_DATE_EXCEL_SERIAL = 46369.0
RESTORE_TIME_EXCEL_SERIAL = 0.375
RESTORE_TIMESTAMP = "2026-12-13T14:00:00"
FACT_ROW = (
    REPLACEMENT_ID,
    "SESSION-SYNTH-001",
    PATIENT_ID,
    "THERAPIST-OLD",
    "THERAPIST-NEW",
    RESTORE_DATE_EXCEL_SERIAL,
    RESTORE_TIME_EXCEL_SERIAL,
    "temporary replacement",
    "PHYSIO",
)
LEDGER_ROW_IMMUTABLE = (
    REPLACEMENT_ID,
    RESTORE_DATE_EXCEL_SERIAL,
    "replacement",
    PATIENT_ID,
    "FICTIONAL PATIENT",
    "THERAPIST-OLD 08:00",
    "THERAPIST-NEW 09:00",
    "temporary replacement",
    23,
)


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _normalize_vba_code_module_text(source: str) -> str:
    """Normalize VBIDE CRLF/CR/LF output for deterministic source anchors."""
    return source.replace("\r\n", "\n").replace("\r", "\n")


def _restore_vba_code_module_line_endings(source: str) -> str:
    """Use Windows CRLF when sending instrumented source back to VBIDE."""
    return _normalize_vba_code_module_text(source).replace("\n", "\r\n")


def _replace_vba_instrumentation_anchor(
    procedure: str, old_text: str, new_text: str
) -> str:
    """Replace one VBA anchor, tolerating VBIDE case and whitespace/indentation changes."""
    if old_text in procedure:
        return procedure.replace(old_text, new_text, 1)

    tokens = old_text.strip().split()
    if not tokens:
        raise ValueError("Empty VBA instrumentation anchor")
    pattern = r"(?m)^[ \t]*" + r"\s+".join(re.escape(token) for token in tokens)
    pattern += r"[ \t]*(?=\n|$)"
    updated, count = re.subn(
        pattern,
        lambda _match: new_text.rstrip("\n"),
        procedure,
        count=1,
        flags=re.IGNORECASE,
    )
    if count != 1:
        first_token = tokens[0]
        candidates = [
            line.strip()
            for line in procedure.splitlines()
            if first_token.casefold() in line.casefold()
        ][:8]
        raise RuntimeError(
            "Synthetic renderer anchor could not be matched after whitespace "
            f"normalization: {old_text[:100]!r}; candidates={candidates!r}"
        )
    return updated


def _macro_action_name(value: Any) -> str:
    action = str(value or "").strip()
    return action.rsplit("!", 1)[-1]


def _add_daily_input_stub(workbook) -> None:
    component = workbook.VBProject.VBComponents.Add(1)
    component.Name = "modDailyInputAction"
    component.CodeModule.AddFromString(
        "Option Explicit\n"
        "Public Function DailyInputJournalApplyEnabled() As Boolean\n"
        "    DailyInputJournalApplyEnabled = False\n"
        "End Function"
    )


def _add_facts_sheet(workbook):
    sheet = workbook.Worksheets.Add(After=workbook.Worksheets.Item(int(workbook.Worksheets.Count)))
    sheet.Name = "DAILY_REPLACEMENT_FACTS"
    for column, header in enumerate(FACT_HEADERS, start=1):
        sheet.Cells(1, column).Value2 = header
    for column, value in enumerate(FACT_ROW + (ACTIVE_STATUS,), start=1):
        sheet.Cells(2, column).Value2 = value
    # Match the real Excel storage contract: dates and times are numeric
    # Value2 serials; NumberFormat controls their displayed Greek text.
    sheet.Cells(2, 6).NumberFormat = "η/μ/εεεε"
    sheet.Cells(2, 7).NumberFormat = "ω:λλ"
    sheet.Visible = 2  # xlSheetVeryHidden
    return sheet


def _add_master_and_planner(workbook):
    master = workbook.Worksheets.Add(After=workbook.Worksheets.Item(int(workbook.Worksheets.Count)))
    master.Name = "MASTER_SCHEDULE"
    headers = (
        "Μολυσματικός", "Θάλαμος", "Ασθενής", "ΦΘ", "Ρομποτικό",
        "Πισίνα", "Ανακλινόμενο", "Εργο", "Λογο", "ΕΦΑ", "Κατάσταση",
    )
    for column, header in enumerate(headers, start=1):
        master.Cells(1, column).Value2 = header
    master.Cells(2, 14).Value2 = "N_OUT_OF_SCHEMA_SENTINEL"
    master.Cells(2, 16).Formula = "=7+11"

    planner = workbook.Worksheets.Add(After=master)
    planner.Name = "PATIENT_PLANNER"
    planner.Cells(1, 1).Value2 = "PatientID"
    planner.Cells(1, 2).Value2 = "Room"
    planner.Cells(1, 3).Value2 = "Patient"
    planner.Cells(1, 4).Value2 = "Infectious"
    planner.Cells(1, 5).Value2 = "Status"
    planner.Cells(1, 6).Value2 = "PT"
    planner.Cells(1, 9).Value2 = "Robotic"
    planner.Cells(1, 12).Value2 = "Reclining"
    planner.Cells(1, 14).Value2 = "Pool"
    planner.Cells(1, 16).Value2 = "Occupational"
    planner.Cells(1, 18).Value2 = "Speech"
    planner.Cells(1, 20).Value2 = "EFA"
    planner.Cells(2, 1).Value2 = PATIENT_ID
    planner.Cells(2, 2).Value2 = "A01"
    planner.Cells(2, 3).Value2 = "FICTIONAL PATIENT"
    planner.Cells(2, 4).Value2 = False
    planner.Cells(2, 5).Value2 = "ACTIVE"
    planner.Cells(2, 6).Value2 = "08:00"
    for column in (9, 12, 14, 16, 18, 20):
        planner.Cells(2, column).Value2 = "NO"

    # Create the local source sheet before assigning formulas, otherwise Excel
    # interprets PATIENT_PLANNER as an external workbook reference.
    formulas = Win32ComMasterProjectionBackend._canonical_formula_templates(11)
    for column, formula in formulas.items():
        master.Cells(2, column).Formula = formula
    return master, planner


def _add_statistics_sheet(workbook):
    sheet = workbook.Worksheets.Add(After=workbook.Worksheets.Item(int(workbook.Worksheets.Count)))
    sheet.Name = "DAILY_STATISTICS"
    sheet.Range("A1:C1").Merge()
    sheet.Range("A1").Value2 = REPORT_TITLE
    for column, header in enumerate(DailyStatisticsRestoreAdapter._headers, start=1):
        sheet.Cells(3, column).Value2 = header
    for row, key in enumerate(DailyStatisticsRestoreAdapter._keys, start=4):
        sheet.Cells(row, 1).Value2 = key
        sheet.Cells(row, 2).Value2 = f"Synthetic {key}"
        sheet.Cells(row, 3).Value2 = 1
    sheet.Columns("A").ColumnWidth = 24
    sheet.Columns("B").ColumnWidth = 34
    sheet.Columns("C").ColumnWidth = 18
    sheet.Range("D1").Value2 = "D_OUT_OF_SCOPE_SENTINEL"
    sheet.Range("D14").Value2 = "D14_OUT_OF_SCOPE_SENTINEL"
    return sheet


def _write_manifest(path: Path, preview_path: Path) -> dict[str, Any]:
    manifest = {
        "manifest_version": 1,
        "preview_path": str(preview_path.resolve()),
        "target_date": RESTORE_DATE,
        "replacement_ids": [REPLACEMENT_ID],
        "ledger_schema": "MODERN_A_L",
        "master_projection": [
            {
                "target_row": 2,
                "planner_row": 2,
                "patient_id": PATIENT_ID,
                "room": "A01",
                "display_name": "FICTIONAL PATIENT",
                "infectious": False,
                "status": "ACTIVE",
                "responsible_doctor": None,
                "psychology_display": None,
            }
        ],
        "therapist_patches": [
            {
                "sheet": "THERAPIST_DAILY",
                "cell": "B2",
                "value": "AFTER",
                "intent": "value",
                "source_tag": "synthetic-native-fixture",
            }
        ],
    }
    path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return manifest


def _instrument_synthetic_renderer(workbook) -> None:
    """Add diagnostic-only stage reporting to the synthetic VBA renderer."""
    component = workbook.VBProject.VBComponents.Item("modDailyChangeLedger")
    code_module = component.CodeModule
    source = _normalize_vba_code_module_text(
        str(code_module.Lines(1, int(code_module.CountOfLines)))
    )
    start = source.index("Public Sub RefreshDailyChangeLedgerView()")
    end = source.index("End Sub", start) + len("End Sub")
    procedure = source[start:end]
    replacements = (
        (
            "    Dim statusText As String, changeType As String\n",
            "    Dim statusText As String, changeType As String\n"
            "    Dim renderStage As String, renderErrorNumber As Long, renderErrorDescription As String\n",
        ),
        ("    On Error GoTo RenderError\n", "    On Error GoTo RenderError\n    renderStage = \"resolve worksheets\"\n"),
        ("    lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row\n",
         "    renderStage = \"read ledger extent\"\n    lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row\n"),
        ("    For shapeIndex = wsDaily.Shapes.Count To 1 Step -1\n",
         "    renderStage = \"delete owned controls\"\n    For shapeIndex = wsDaily.Shapes.Count To 1 Step -1\n"),
        ("    If previousStartRow > 0 Then\n",
         "    renderStage = \"clear previous panel\"\n    If previousStartRow > 0 Then\n"),
        ("    Set lastDataCell = wsDaily.Cells.Find(What:=\"*\", After:=wsDaily.Cells(1, 1), _\n",
         "    renderStage = \"find last therapist schedule cell\"\n    Set lastDataCell = wsDaily.Cells.Find(What:=\"*\", After:=wsDaily.Cells(1, 1), _\n"),
        ("    wsDaily.Cells(startRow, 1).Value = \"Αλλαγές ημέρας\"\n",
         "    renderStage = \"write panel heading and headers\"\n    wsDaily.Cells(startRow, 1).Value = \"Αλλαγές ημέρας\"\n"),
        ("    displayRow = startRow + 2\n",
         "    renderStage = \"write ledger rows and row controls\"\n    displayRow = startRow + 2\n"),
        ("    Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow + 1, 2).Left, wsDaily.Cells(displayRow + 1, 2).Top, 170, 26)\n",
         "    renderStage = \"create bulk Restore Selected control\"\n    Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow + 1, 2).Left, wsDaily.Cells(displayRow + 1, 2).Top, 170, 26)\n"),
        ("    Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow + 1, 5).Left, wsDaily.Cells(displayRow + 1, 5).Top, 145, 26)\n",
         "    renderStage = \"create bulk Restore All control\"\n    Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow + 1, 5).Left, wsDaily.Cells(displayRow + 1, 5).Top, 145, 26)\n"),
        ("    wsDaily.Columns(\"A\").ColumnWidth = 8\n",
         "    renderStage = \"set panel column widths\"\n    wsDaily.Columns(\"A\").ColumnWidth = 8\n"),
        ("RenderError:\n    MsgBox \"Δεν ήταν δυνατή η εμφάνιση της λίστας αλλαγών: \" & Err.Description, vbExclamation, \"Αλλαγές ημέρας\"\nEnd Sub",
         "RenderError:\n"
         "    renderErrorNumber = Err.Number\n"
         "    renderErrorDescription = Err.Description\n"
         "    Err.Clear\n"
         "    Err.Raise vbObjectError + 2999, \"RefreshDailyChangeLedgerView\", _\n"
         "        \"DIOMIL_RENDER_STAGE=\" & renderStage & \"; ORIGINAL_VBA_ERROR=\" & CStr(renderErrorNumber) & \"; \" & renderErrorDescription\n"
         "End Sub"),
    )
    for old_text, new_text in replacements:
        procedure = _replace_vba_instrumentation_anchor(
            procedure, old_text, new_text
        )
    instrumented = source[:start] + procedure + source[end:]
    code_module.DeleteLines(1, int(code_module.CountOfLines))
    code_module.AddFromString(_restore_vba_code_module_line_endings(instrumented))


def _preflight_and_instrument_adapter_renderer(adapters):
    """Run every production preflight before instrumenting the disposable target VBA."""
    if tuple(adapters) != RESTORE_SHEET_ORDER:
        raise RuntimeError("Restore adapters must match the exact five-sheet order")

    for name in RESTORE_SHEET_ORDER:
        adapter = adapters[name]
        if adapter.sheet_name != name:
            raise RuntimeError(f"Adapter identity mismatch for {name}")
        print(f"NATIVE_PREFLIGHT_ADAPTER={name}", flush=True)
        try:
            adapter.preflight()
        except Exception as exc:
            print(f"NATIVE_PREFLIGHT_FAILURE_ADAPTER={name}", flush=True)
            print(
                "NATIVE_PREFLIGHT_FAILURE_OPERATION="
                + str(getattr(adapter, "_preflight_stage", "not_instrumented")),
                flush=True,
            )
            print(f"NATIVE_PREFLIGHT_FAILURE_TYPE={type(exc).__name__}", flush=True)
            print(f"NATIVE_PREFLIGHT_FAILURE_REPR={exc!r}", flush=True)
            print(f"NATIVE_PREFLIGHT_FAILURE_ARGS={getattr(exc, 'args', None)!r}", flush=True)
            print(f"NATIVE_PREFLIGHT_FAILURE_EXCEPINFO={getattr(exc, 'excepinfo', None)!r}", flush=True)
            if name == "THERAPIST_DAILY":
                try:
                    ledger_adapter = adapter.ledger_adapter
                    ledger_sheet = ledger_adapter.target
                    ledger_rows = []
                    expected_owned_names = {"ekaLedger_RestoreSelected", "ekaLedger_RestoreAll"}
                    for ledger_row in adapter._ledger_rows():
                        change_id = str(ledger_sheet.Cells(ledger_row, 1).Value2 or "")
                        change_type = str(ledger_sheet.Cells(ledger_row, 3).Value2 or "").strip().lower()
                        status = str(ledger_sheet.Cells(ledger_row, 10).Value2 or "").strip().upper()
                        display_row = ledger_sheet.Cells(ledger_row, ledger_adapter.schema.display_row_column).Value2
                        ledger_rows.append({
                            "row": ledger_row,
                            "change_id": change_id,
                            "change_type": change_type,
                            "status": status,
                            "display_row": display_row,
                        })
                        if status == "ACTIVE" and change_type in adapter._SUPPORTED_RESTORE_TYPES:
                            expected_owned_names.update((
                                f"ekaLedger_Select_{ledger_row}",
                                f"ekaLedger_Restore_{ledger_row}",
                            ))
                    shape_signatures = adapter._shape_signature(adapter.target)
                    actual_owned_names = sorted(
                        str(item[0]) for item in shape_signatures
                        if adapter._is_owned_shape(item)
                    )
                    shapes = [
                        {
                            "name": str(item[0]),
                            "shape_type": item[1],
                            "on_action": str(item[2]),
                            "address": str(item[3]),
                            "row": item[4],
                            "form_control_type": item[11],
                            "control_value": item[12],
                            "text": str(item[13]),
                        }
                        for item in shape_signatures
                    ]
                    diagnostic = {
                        "failure": str(exc),
                        "expected_owned_names": sorted(expected_owned_names),
                        "actual_owned_names": actual_owned_names,
                        "ledger_rows": ledger_rows,
                        "shapes": shapes,
                    }
                    print(
                        "THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC="
                        + json.dumps(diagnostic, ensure_ascii=False, default=str, sort_keys=True)
                    )
                except Exception as diagnostic_exc:
                    print(
                        "THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC_FAILED="
                        + repr(diagnostic_exc)
                    )
            raise

    therapist = adapters["THERAPIST_DAILY"]
    # Only the writable synthetic target executes the renderer. The read-only
    # preview remains byte-for-byte untouched after its source verification.
    _instrument_synthetic_renderer(therapist.target_workbook)

    original_preflights = {}
    for name in RESTORE_SHEET_ORDER:
        adapter = adapters[name]
        original_preflights[name] = adapter.preflight
        adapter.preflight = lambda: None
    return original_preflights


def _create_template(excel, output: Path) -> Path:
    template_path = output / "FICTIONAL_RESTORE_TEMPLATE.xlsm"
    workbook, daily, ledger = _make_workbook(excel, template_path)
    try:
        _add_daily_input_stub(workbook)
        facts = _add_facts_sheet(workbook)
        _add_master_and_planner(workbook)
        _add_statistics_sheet(workbook)

        widths = {"A": 8.0, "B": 28.0, "C": 24.0, "D": 24.0, "E": 30.0, "F": 18.0, "G": 21.0}
        for column, width in widths.items():
            daily.Columns(column).ColumnWidth = width
        daily.Range("B2").Value2 = "BEFORE"

        if tuple(str(ledger.Cells(1, col).Value2 or "") for col in range(1, 13)) != LEDGER_HEADERS:
            raise RuntimeError("Synthetic ledger header fixture mismatch")
        if tuple(str(facts.Cells(1, col).Value2 or "") for col in range(1, 11)) != FACT_HEADERS:
            raise RuntimeError("Synthetic facts header fixture mismatch")

        for column, value in enumerate(LEDGER_ROW_IMMUTABLE + (ACTIVE_STATUS, None, 17), start=1):
            ledger.Cells(2, column).Value2 = value
        # The ledger Date field follows the established Excel serial model.
        # Keep the display format and column width valid after save/reopen.
        ledger.Cells(2, 2).NumberFormat = "η/μ/εεεε"
        ledger.Columns(2).ColumnWidth = 14.0
        excel.Run(f"'{workbook.Name}'!RefreshDailyChangeLedgerView")
        ledger.Visible = 2  # xlSheetVeryHidden
        daily.Activate()
        workbook.Save()
    finally:
        workbook.Close(SaveChanges=True)
    return template_path


def _create_preview(excel, template_path: Path, preview_path: Path) -> None:
    shutil.copy2(template_path, preview_path)
    workbook = excel.Workbooks.Open(str(preview_path), UpdateLinks=0, ReadOnly=False)
    try:
        workbook.Worksheets("DAILY_REPLACEMENT_FACTS").Cells(2, 10).Value2 = RESTORED_STATUS
        ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
        ledger.Cells(2, 10).Value2 = RESTORED_STATUS
        ledger.Cells(2, 11).Value2 = RESTORE_TIMESTAMP
        workbook.Worksheets("THERAPIST_DAILY").Range("B2").Value2 = "AFTER"
        statistics = workbook.Worksheets("DAILY_STATISTICS")
        for row in range(4, 14):
            statistics.Cells(row, 3).Value2 = 2
        excel.Run(f"'{workbook.Name}'!RefreshDailyChangeLedgerView")
        workbook.Save()
    finally:
        workbook.Close(SaveChanges=True)


def _open_pair(excel, target_path: Path, preview_path: Path):
    target = excel.Workbooks.Open(str(target_path), UpdateLinks=0, ReadOnly=False)
    preview = excel.Workbooks.Open(str(preview_path), UpdateLinks=0, ReadOnly=True)
    if bool(target.ReadOnly) or not bool(preview.ReadOnly):
        raise RuntimeError("Synthetic target/preview read-only state mismatch")
    return target, preview


def _close_pair(target, preview) -> None:
    if preview is not None:
        preview.Close(SaveChanges=False)
    if target is not None:
        target.Close(SaveChanges=False)


def _matches_excel_numeric_value(actual: Any, expected: int | float) -> bool:
    """Compare Excel COM numeric values without int/float string-format drift."""
    return (
        not isinstance(actual, bool)
        and isinstance(actual, (int, float))
        and actual == expected
    )


def _assert_state(workbook, *, restored: bool) -> None:
    expected_status = RESTORED_STATUS if restored else ACTIVE_STATUS
    expected_therapist = "AFTER" if restored else "BEFORE"
    expected_statistic = 2 if restored else 1

    facts = workbook.Worksheets("DAILY_REPLACEMENT_FACTS")
    ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
    daily = workbook.Worksheets("THERAPIST_DAILY")
    master = workbook.Worksheets("MASTER_SCHEDULE")
    statistics = workbook.Worksheets("DAILY_STATISTICS")

    actual_facts_immutable = tuple(
        facts.Cells(2, column).Value2 for column in range(1, 10)
    )
    if actual_facts_immutable != FACT_ROW:
        differences = []
        for column, (expected, actual) in enumerate(
            zip(FACT_ROW, actual_facts_immutable), start=1
        ):
            if expected != actual:
                cell = facts.Cells(2, column)
                differences.append({
                    "column": column,
                    "address": str(cell.Address),
                    "expected": repr(expected),
                    "expected_type": type(expected).__name__,
                    "actual": repr(actual),
                    "actual_type": type(actual).__name__,
                    "number_format": str(cell.NumberFormat),
                    "display_text": str(cell.Text),
                    "formula": str(cell.Formula),
                })
        raise RuntimeError(
            "Reopened DAILY_REPLACEMENT_FACTS immutable A:I fields mismatch: "
            + json.dumps(differences, ensure_ascii=False, sort_keys=True)
        )
    if str(facts.Cells(2, 6).NumberFormat) != "η/μ/εεεε":
        raise RuntimeError("Reopened DAILY_REPLACEMENT_FACTS date NumberFormat mismatch")
    if str(facts.Cells(2, 7).NumberFormat) != "ω:λλ":
        raise RuntimeError("Reopened DAILY_REPLACEMENT_FACTS time NumberFormat mismatch")
    if str(facts.Cells(2, 10).Value2) != expected_status:
        raise RuntimeError("Reopened DAILY_REPLACEMENT_FACTS status mismatch")
    if int(facts.Visible) != 2:
        raise RuntimeError("Reopened DAILY_REPLACEMENT_FACTS is not VeryHidden")

    actual_ledger_immutable = tuple(
        ledger.Cells(2, column).Value2 for column in range(1, 10)
    )
    if actual_ledger_immutable != LEDGER_ROW_IMMUTABLE:
        differences = []
        for column, (expected, actual) in enumerate(
            zip(LEDGER_ROW_IMMUTABLE, actual_ledger_immutable), start=1
        ):
            if expected != actual:
                cell = ledger.Cells(2, column)
                differences.append({
                    "column": column,
                    "address": str(cell.Address),
                    "header": str(ledger.Cells(1, column).Value2 or ""),
                    "expected": repr(expected),
                    "expected_type": type(expected).__name__,
                    "actual": repr(actual),
                    "actual_type": type(actual).__name__,
                    "number_format": str(cell.NumberFormat),
                    "display_text": str(cell.Text),
                    "formula": str(cell.Formula),
                })
        raise RuntimeError(
            "Reopened DAILY_CHANGE_LEDGER immutable A:I fields mismatch: "
            + json.dumps(differences, ensure_ascii=False, sort_keys=True)
        )
    if str(ledger.Cells(2, 2).NumberFormat) != "η/μ/εεεε":
        raise RuntimeError("Reopened DAILY_CHANGE_LEDGER date NumberFormat mismatch")
    if float(ledger.Columns(2).ColumnWidth) < 14.0:
        raise RuntimeError("Reopened DAILY_CHANGE_LEDGER date column width mismatch")
    if str(ledger.Cells(2, 10).Value2) != expected_status:
        raise RuntimeError("Reopened DAILY_CHANGE_LEDGER status mismatch")
    restored_at = str(ledger.Cells(2, 11).Value2 or "")
    if restored and not restored_at:
        raise RuntimeError("Reopened ledger RestoredAt is blank")
    if not restored and restored_at:
        raise RuntimeError("Rollback did not restore blank ledger RestoredAt")
    # DisplayRow (ledger column L) is renderer-owned derived state. The VBA
    # renderer rewrites it to the actual panel row on every refresh; it is not
    # an immutable source field and must be checked against the rendered panel.
    display_row_value = ledger.Cells(2, 12).Value2
    if not isinstance(display_row_value, (int, float)) or int(display_row_value) <= 0:
        raise RuntimeError(
            "Reopened ledger DisplayRow is not a positive numeric row: "
            + repr(display_row_value)
        )
    display_row = int(display_row_value)
    panel_start_row = display_row - 2
    if str(daily.Cells(display_row, 2).Value2 or "") != "FICTIONAL PATIENT":
        raise RuntimeError(
            "Reopened ledger DisplayRow does not point to its patient panel row: "
            + json.dumps({
                "display_row": display_row,
                "patient_cell": str(daily.Cells(display_row, 2).Address),
                "patient_value": repr(daily.Cells(display_row, 2).Value2),
            }, ensure_ascii=False, sort_keys=True)
        )
    if int(ledger.Visible) != 2:
        raise RuntimeError("Reopened DAILY_CHANGE_LEDGER is not VeryHidden")

    expected_panel_status = "Επαναφέρθηκε" if restored else "Ενεργή αλλαγή"
    expected_panel = (
        "Αλλαγές ημέρας",
        "✓", "Ασθενής / Θεραπευτής", "Από", "Προς", "Αιτία", "Κατάσταση", "Ενέργεια",
        "FICTIONAL PATIENT",
        "THERAPIST-OLD 08:00",
        "THERAPIST-NEW 09:00",
        "Απουσία θεραπευτή",
        expected_panel_status,
    )
    actual_panel = (
        str(daily.Cells(panel_start_row, 1).Value2 or ""),
        *(str(daily.Cells(panel_start_row + 1, column).Value2 or "") for column in range(1, 8)),
        *(str(daily.Cells(display_row, column).Value2 or "") for column in range(2, 7)),
    )
    if actual_panel != expected_panel:
        raise RuntimeError(
            "Reopened THERAPIST_DAILY ledger panel anchor/content mismatch: "
            + json.dumps({
                "panel_start_row": panel_start_row,
                "display_row": display_row,
                "expected": expected_panel,
                "actual": actual_panel,
            }, ensure_ascii=False, sort_keys=True)
        )
    if daily.Cells(display_row, 7).Value2 not in (None, ""):
        raise RuntimeError("Reopened THERAPIST_DAILY panel action cell is unexpectedly populated")
    expected_widths = (8.0, 28.0, 24.0, 24.0, 30.0, 18.0, 21.0)
    actual_widths = tuple(float(daily.Columns(column).ColumnWidth) for column in "ABCDEFG")
    if actual_widths != expected_widths:
        raise RuntimeError("Reopened THERAPIST_DAILY panel column widths mismatch")

    if str(daily.Range("B2").Value2) != expected_therapist:
        raise RuntimeError("Reopened THERAPIST_DAILY patch mismatch")
    if str(daily.Range("A10").Value2) != "FICTIONAL THERAPIST SCHEDULE":
        raise RuntimeError("THERAPIST_DAILY program sentinel changed")
    if str(daily.Range("D10").Value2) != "PROGRAM CELL MUST SURVIVE":
        raise RuntimeError("THERAPIST_DAILY program cell changed")
    if str(daily.Range("H10").Value2) != "OUTSIDE PANEL SENTINEL":
        raise RuntimeError("THERAPIST_DAILY foreign cell changed")
    if str(statistics.Range("A1").Value2 or "") != REPORT_TITLE:
        raise RuntimeError("Reopened DAILY_STATISTICS report title mismatch")
    if tuple(str(statistics.Cells(3, column).Value2 or "") for column in range(1, 4)) != (
        "Δείκτης", "Περιγραφή", "Τιμή"
    ):
        raise RuntimeError("Reopened DAILY_STATISTICS A3:C3 headers mismatch")
    if tuple(str(statistics.Cells(row, 1).Value2 or "") for row in range(4, 14)) != DailyStatisticsRestoreAdapter._keys:
        raise RuntimeError("Reopened DAILY_STATISTICS report key sequence mismatch")
    actual_statistics = tuple(
        statistics.Cells(row, 3).Value2 for row in range(4, 14)
    )
    for row, actual in enumerate(actual_statistics, start=4):
        if (
            not _matches_excel_numeric_value(actual, expected_statistic)
        ):
            cell = statistics.Cells(row, 3)
            difference = {
                "cell": str(cell.Address),
                "expected": repr(expected_statistic),
                "expected_type": type(expected_statistic).__name__,
                "actual": repr(actual),
                "actual_type": type(actual).__name__,
                "number_format": str(cell.NumberFormat),
                "display_text": str(cell.Text),
                "formula": str(cell.Formula),
            }
            raise RuntimeError(
                "Reopened DAILY_STATISTICS C4:C13 numeric values mismatch: "
                + json.dumps(difference, ensure_ascii=False, sort_keys=True)
            )
    if tuple(float(statistics.Columns(column).ColumnWidth) for column in "ABC") != (24.0, 34.0, 18.0):
        raise RuntimeError("Reopened DAILY_STATISTICS column widths mismatch")
    if str(statistics.Range("D1").Value2) != "D_OUT_OF_SCOPE_SENTINEL":
        raise RuntimeError("DAILY_STATISTICS D1 out-of-scope sentinel changed")
    if str(statistics.Range("D14").Value2) != "D14_OUT_OF_SCOPE_SENTINEL":
        raise RuntimeError("DAILY_STATISTICS D14 out-of-scope sentinel changed")
    if str(master.Cells(2, 14).Value2) != "N_OUT_OF_SCHEMA_SENTINEL":
        raise RuntimeError("MASTER_SCHEDULE N sentinel changed")
    if str(master.Cells(2, 16).Formula) != "=7+11":
        raise RuntimeError("MASTER_SCHEDULE P sentinel changed")
    for column, formula in Win32ComMasterProjectionBackend._canonical_formula_templates(11).items():
        if str(master.Cells(2, column).Formula) != formula:
            raise RuntimeError(f"MASTER_SCHEDULE formula mismatch at column {column}")
    if int(facts.Visible) != 2 or int(ledger.Visible) != 2:
        raise RuntimeError("VeryHidden facts/ledger visibility changed")
    names = {
        str(daily.Shapes.Item(index).Name)
        for index in range(1, int(daily.Shapes.Count) + 1)
    }
    for foreign in ("ekaLedger_Restore_999", "external_program_button", "ekaLedger_Select_foreign", "ekaLedger_Restore_998"):
        if foreign not in names:
            raise RuntimeError(f"Foreign THERAPIST_DAILY control {foreign} was not preserved")
    foreign_actions = {
        "ekaLedger_Restore_999": "ForeignActionMustSurvive",
        "external_program_button": "ExternalProgramAction",
    }
    for shape_name, expected_action in foreign_actions.items():
        if _macro_action_name(daily.Shapes.Item(shape_name).OnAction) != expected_action:
            raise RuntimeError(f"Foreign THERAPIST_DAILY action changed for {shape_name}")
    for shape_name, expected_action in (
        ("ekaLedger_RestoreSelected", "RestoreSelectedDailyChanges"),
        ("ekaLedger_RestoreAll", "RestoreAllDailyChanges"),
    ):
        if shape_name not in names or _macro_action_name(daily.Shapes.Item(shape_name).OnAction) != expected_action:
            raise RuntimeError(f"Reopened THERAPIST_DAILY bulk Restore control mismatch: {shape_name}")
        expected_bulk_control_row = display_row + 2
        actual_bulk_control_row = int(daily.Shapes.Item(shape_name).TopLeftCell.Row)
        if actual_bulk_control_row != expected_bulk_control_row:
            raise RuntimeError(
                "Reopened THERAPIST_DAILY bulk Restore control row mismatch: "
                + json.dumps({
                    "shape": shape_name,
                    "expected_row": expected_bulk_control_row,
                    "actual_row": actual_bulk_control_row,
                    "display_row": display_row,
                    "address": str(daily.Shapes.Item(shape_name).TopLeftCell.Address),
                }, ensure_ascii=False, sort_keys=True)
            )
    if restored and "ekaLedger_Restore_2" in names:
        raise RuntimeError("Restored ledger row still exposes an active Restore button")
    if restored and "ekaLedger_Select_2" in names:
        raise RuntimeError("Restored ledger row still exposes an active selection checkbox")
    if any(name.startswith("Button ") for name in names):
        raise RuntimeError("Renderer left an unnamed default Form Control behind")
    if not restored:
        if "ekaLedger_Restore_2" not in names:
            raise RuntimeError("Rollback did not restore the active row Restore button")
        row_button = daily.Shapes.Item("ekaLedger_Restore_2")
        if _macro_action_name(row_button.OnAction) != "RestoreDailyChangeRow":
            raise RuntimeError("Reopened THERAPIST_DAILY row Restore action mismatch")
        actual_restore_row = int(row_button.TopLeftCell.Row)
        if actual_restore_row != display_row:
            raise RuntimeError(
                "Reopened THERAPIST_DAILY row Restore control position mismatch: "
                + json.dumps({
                    "expected_row": display_row,
                    "actual_row": actual_restore_row,
                    "address": str(row_button.TopLeftCell.Address),
                }, ensure_ascii=False, sort_keys=True)
            )
        if "ekaLedger_Select_2" not in names:
            raise RuntimeError("Rollback did not restore the active row checkbox")
        checkbox = daily.Shapes.Item("ekaLedger_Select_2")
        actual_checkbox_row = int(checkbox.TopLeftCell.Row)
        if actual_checkbox_row != display_row:
            raise RuntimeError(
                "Reopened THERAPIST_DAILY row checkbox position mismatch: "
                + json.dumps({
                    "expected_row": display_row,
                    "actual_row": actual_checkbox_row,
                    "address": str(checkbox.TopLeftCell.Address),
                }, ensure_ascii=False, sort_keys=True)
            )
    if not bool(workbook.HasVBProject):
        raise RuntimeError("Synthetic workbook VBA project did not persist")


class _FailAfterCommit:
    def __init__(self, inner, sheet_name: str):
        self._inner = inner
        self.sheet_name = sheet_name
        self.did_commit = False

    def __getattr__(self, name: str):
        return getattr(self._inner, name)

    def commit_owned_state(self) -> None:
        self._inner.commit_owned_state()
        self.did_commit = True
        raise RuntimeError(f"INJECTED_FAILURE_AFTER_COMMIT:{self.sheet_name}")


def _write_case_manifest(output: Path, case_name: str, preview_path: Path) -> Path:
    manifest_path = output / f"{case_name}_MANIFEST.json"
    _write_manifest(manifest_path, preview_path)
    return manifest_path


def diagnose(output_dir: Path) -> int:
    if sys.platform != "win32":
        print("SAFETY STOP: Windows + native Excel required")
        return 2
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        print("SAFETY STOP: pywin32 is required")
        return 2

    if (
        "DailyRestoreNativeAccepted = False" not in EFFECTIVE_VBA_CODE
        or "vbObjectError + 2912" not in EFFECTIVE_VBA_CODE
    ):
        print("SAFETY STOP: VBA Restore fail-closed gate is not present")
        return 2

    output = output_dir.resolve()
    output.mkdir(parents=True, exist_ok=False)
    excel = None
    target = preview = reopened = template_workbook = None
    native_stage = "dispatch_excel"
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 1  # Synthetic workbook contains only reviewed fixture code.

        native_stage = "create_synthetic_template"
        print(f"NATIVE_STAGE={native_stage}", flush=True)
        template_path = _create_template(excel, output)
        template_hash = _sha256(template_path)
        native_stage = "create_readonly_preview_template"
        print(f"NATIVE_STAGE={native_stage}", flush=True)
        preview_template = output / "FICTIONAL_RESTORE_PREVIEW_TEMPLATE.xlsm"
        _create_preview(excel, template_path, preview_template)
        preview_template_hash = _sha256(preview_template)

        # Success path: exercise the actual in-session Python bridge against already-open workbooks.
        success_target = output / "SUCCESS_TARGET.xlsm"
        success_preview = output / "SUCCESS_PREVIEW.xlsm"
        shutil.copy2(template_path, success_target)
        shutil.copy2(preview_template, success_preview)
        success_manifest = _write_case_manifest(output, "SUCCESS", success_preview)
        success_response = output / "SUCCESS_RESPONSE.json"
        native_stage = "open_success_workbook_pair"
        print(f"NATIVE_STAGE={native_stage}", flush=True)
        target, preview = _open_pair(excel, success_target, success_preview)
        original_bridge_executor = in_session_bridge.execute_restore_transaction

        def instrument_after_bridge_preflight(adapters, *, save_workbook):
            nonlocal native_stage
            native_stage = "preflight_success_adapters"
            print(f"NATIVE_STAGE={native_stage}", flush=True)
            original_preflights = _preflight_and_instrument_adapter_renderer(adapters)
            try:
                return original_bridge_executor(adapters, save_workbook=save_workbook)
            finally:
                for name, preflight in original_preflights.items():
                    adapters[name].preflight = preflight

        native_stage = "execute_five_adapter_success_transaction"
        print(f"NATIVE_STAGE={native_stage}", flush=True)
        in_session_bridge.execute_restore_transaction = instrument_after_bridge_preflight
        try:
            success = run_in_session_restore(
                target_path=success_target,
                preview_path=success_preview,
                manifest_path=success_manifest,
                excel_hwnd=int(excel.Hwnd),
                response_path=success_response,
                application=excel,
            )
        finally:
            in_session_bridge.execute_restore_transaction = original_bridge_executor
        if not success.get("ok") or not success.get("commit_verified"):
            raise RuntimeError(f"Five-adapter success path did not verify: {success!r}")
        if tuple(success.get("committed_sheets", ())) != RESTORE_SHEET_ORDER:
            raise RuntimeError("Success path committed sheet order mismatch")
        _close_pair(target, preview)
        target = preview = None

        excel.AutomationSecurity = 3  # Read-only verification does not need macros.
        native_stage = "reopen_success_workbook_readonly"
        print(f"NATIVE_STAGE={native_stage}", flush=True)
        reopened = excel.Workbooks.Open(str(success_target), UpdateLinks=0, ReadOnly=True)
        _assert_state(reopened, restored=True)
        reopened.Close(SaveChanges=False)
        reopened = None
        if _sha256(success_preview) != _sha256(preview_template):
            raise RuntimeError("Success transaction modified its read-only preview workbook")

        # The success reopen above deliberately disabled macros. Re-enable them
        # only for the disposable synthetic rollback fixtures, whose embedded
        # schema marker is read through the workbook VBA project.
        excel.AutomationSecurity = 1
        # Fault injection after each real adapter commit. Every rollback is saved and reopened.
        for failure_sheet in RESTORE_SHEET_ORDER:
            case_name = "ROLLBACK_" + failure_sheet
            case_target = output / f"{case_name}_TARGET.xlsm"
            case_preview = output / f"{case_name}_PREVIEW.xlsm"
            shutil.copy2(template_path, case_target)
            shutil.copy2(preview_template, case_preview)
            case_manifest = _write_case_manifest(output, case_name, case_preview)
            native_stage = f"open_rollback_pair_{failure_sheet}"
            print(f"NATIVE_STAGE={native_stage}", flush=True)
            target, preview = _open_pair(excel, case_target, case_preview)
            manifest = load_transaction_manifest(case_manifest)
            replacement_ids, projection, therapist_plan = build_transaction_inputs(case_preview, manifest)
            adapters = build_adapters(
                preview,
                target,
                replacement_ids,
                projection,
                therapist_plan,
            )
            original_preflights = _preflight_and_instrument_adapter_renderer(adapters)
            fault_adapter = _FailAfterCommit(adapters[failure_sheet], failure_sheet)
            wrapped = {
                name: fault_adapter if name == failure_sheet else adapter
                for name, adapter in adapters.items()
            }
            try:
                native_stage = f"execute_rollback_{failure_sheet}"
                print(f"NATIVE_STAGE={native_stage}", flush=True)
                execute_restore_transaction(
                    wrapped,
                    save_workbook=lambda: target.Save(),
                )
            except RestoreTransactionError as exc:
                message = str(exc).casefold()
                if not fault_adapter.did_commit:
                    raise RuntimeError(f"{case_name} failed before the injected post-commit point: {exc}") from exc
                if f"commit failed at {failure_sheet}".casefold() not in message or "rollback verified" not in message:
                    raise RuntimeError(f"{case_name} did not verify rollback: {exc}") from exc
            else:
                raise RuntimeError(f"{case_name} unexpectedly committed without injected failure")
            finally:
                for name, preflight in original_preflights.items():
                    adapters[name].preflight = preflight

            _close_pair(target, preview)
            target = preview = None
            excel.AutomationSecurity = 3
            native_stage = f"reopen_rollback_{failure_sheet}_readonly"
            print(f"NATIVE_STAGE={native_stage}", flush=True)
            reopened = excel.Workbooks.Open(str(case_target), UpdateLinks=0, ReadOnly=True)
            _assert_state(reopened, restored=False)
            reopened.Close(SaveChanges=False)
            reopened = None
            if _sha256(case_preview) != _sha256(preview_template):
                raise RuntimeError(f"{case_name} modified its read-only preview workbook")
            excel.AutomationSecurity = 1
            print(f"{case_name}=GREEN")

        if _sha256(template_path) != template_hash:
            raise RuntimeError("Synthetic baseline template changed during diagnostics")
        if _sha256(preview_template) != preview_template_hash:
            raise RuntimeError("Synthetic restored preview template changed during diagnostics")

        print("DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE=GREEN")
        print("SUCCESS_CASE=YES")
        print("MACROS_ENABLED_FOR_SYNTHETIC_FIXTURES=YES")
        print("FAILURE_POINTS_TESTED=5")
        print("ALL_FIVE_PRODUCTION_ADAPTERS_ROLLBACK_AND_REOPEN_VERIFIED=YES")
        print("PREVIEW_WORKBOOKS_UNCHANGED=YES")
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("REAL_PATIENT_DATA_USED=NO")
        print("PRODUCTION_RESTORE_OR_APPLY_INVOKED=NO")
        print("VBA_RESTORE_GATE_REMAINS_CLOSED=YES")
        print(f"NATIVE_OUTPUT={output}")
        return 0
    except Exception as exc:
        print(f"NATIVE_FAILURE_STAGE={native_stage}", flush=True)
        print(f"NATIVE_FAILURE_EXCEPTION_TYPE={type(exc).__name__}", flush=True)
        print(f"NATIVE_FAILURE_EXCEPTION_REPR={exc!r}", flush=True)
        if hasattr(exc, "args"):
            print(f"NATIVE_FAILURE_EXCEPTION_ARGS={exc.args!r}", flush=True)
        if hasattr(exc, "excepinfo"):
            print(f"NATIVE_FAILURE_COM_EXCEPINFO={getattr(exc, 'excepinfo', None)!r}", flush=True)
        raise
    finally:
        if reopened is not None:
            try:
                reopened.Close(SaveChanges=False)
            except Exception:
                pass
        if preview is not None:
            try:
                preview.Close(SaveChanges=False)
            except Exception:
                pass
        if target is not None:
            try:
                target.Close(SaveChanges=False)
            except Exception:
                pass
        if template_workbook is not None:
            try:
                template_workbook.Close(SaveChanges=False)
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
        print(
            "SAFETY STOP: production-adapter native diagnostic failed "
            f"({type(exc).__name__}): {exc}"
        )
        print("PRESERVE_ALL_GENERATED_SYNTHETIC_OUTPUTS=YES")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
