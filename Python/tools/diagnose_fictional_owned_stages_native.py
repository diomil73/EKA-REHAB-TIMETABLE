"""Native execution of parent-owned mutation stages on one brand-new fictional XLSM.

The fixture uses the exact candidate mutation procedures, plus a fixture-only
scope guard. No real H10 VBA is installed or enabled. The harness is the ONLY
Save owner, and proves no inner stage changes the saved file. No existing
workbook is accepted as input; all evidence is retained.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_change_ledger_in_place_vba import HEADERS, VBA_CODE
from rehab_excel.daily_input_owned_routing_candidate import build_detached_h10_owned_routing
from rehab_excel.daily_input_single_owner_contract import _procedure_lines

MARKER = "DIOMIL_FICTIONAL_OWNED_STAGES_V1"
FOLDER_PREFIX = "DIOMIL_SYNTHETIC_OWNED_STAGES_"


class FixtureError(RuntimeError):
    pass


def _require(condition, code):
    if not condition:
        raise FixtureError(code)


def _proc(source, name):
    return "\n".join(line for _, line in _procedure_lines(source, name))


def build_fictional_modules():
    """Copy only exact mutation procedures into a provenance-locked fixture."""
    routed = build_detached_h10_owned_routing()
    action_names = ("ApplyValidatedDailyInputPayload", "StageDailyInputPayloadOwned",
                    "OwnedLedgerDateKey", "StageDailyInputAndLedgerOwned",
                    "ValidatePatchTarget", "ApplyPatch", "VerifyPatch",
                    "ApplySourceTagPresentation", "VerifySourceTagPresentation",
                    "ApplyWholeFontRole", "VerifyWholeFontRole", "ApplyFillRole",
                    "VerifyFillRole", "ApplyBorderRole", "VerifyBorderRole",
                    "ApplyTextRuns", "VerifyTextRuns", "PayloadValue", "ReadUtf8Text")
    replacement_names = ("PersistReplacementPayload", "StageReplacementPayloadOwned",
                         "PersistReplacementFacts", "PersistSuspensions",
                         "FindPatientHeaderRow", "WritePatchPayload", "WriteFactHeaders",
                         "FactHeadersAreValid", "PayloadValue", "ReadUtf8Text")
    action = "Option Explicit\n\n" + "\n\n".join(
        _proc(routed.action_module_source, name) for name in action_names)
    action += "\n\n" + _proc(VBA_CODE, "ValidateDailyChangePayload")
    action += r'''
Public Function H10OwnedStageIsActive() As Boolean
    ' Fictional-only guard. There is NO production gate change.
    If ThisWorkbook.Name <> "fictional-owned-stages.xlsm" Then Exit Function
    If InStr(1, ThisWorkbook.Path, "DIOMIL_SYNTHETIC_OWNED_STAGES_", vbBinaryCompare) = 0 Then Exit Function
    H10OwnedStageIsActive = (ThisWorkbook.Worksheets("FICTIONAL_PROVENANCE").Range("A1").Value2 = "DIOMIL_FICTIONAL_OWNED_STAGES_V1")
End Function

Public Function DailyInputJournalApplyEnabled() As Boolean
    DailyInputJournalApplyEnabled = H10OwnedStageIsActive()
End Function

Public Function FictionalStageInitial(ByVal payloadPath As String) As Boolean
    FictionalStageInitial = StageDailyInputAndLedgerOwned(payloadPath)
End Function
'''
    replacement = 'Option Explicit\n\nPrivate Const FACT_SHEET As String = "DAILY_REPLACEMENT_FACTS"\n\n'
    replacement += "\n\n".join(
        _proc(routed.replacement_module_source, name) for name in replacement_names)
    replacement += r'''
Public Function FictionalStageReplacement(ByVal payloadPath As String) As Boolean
    FictionalStageReplacement = PersistReplacementPayload(payloadPath, True)
End Function
'''
    return action, replacement


def _payload(path, rows):
    with path.open("x", encoding="utf-8-sig", newline="") as stream:
        for row in rows:
            stream.write("\t".join(row) + "\n")


def _patch(sheet, address, value):
    return ("PATCH", sheet, address, "value", value, "0", "default", "", "", "", "", "", "")


def _verify_native(book, *, completed):
    ledger = book.Worksheets("DAILY_CHANGE_LEDGER")
    master = book.Worksheets("MASTER_SCHEDULE")
    daily = book.Worksheets("THERAPIST_DAILY")
    _require(bool(ledger.ProtectContents) and int(ledger.Visible) == 2, "ledger_guard")
    _require(master.Range("D5").Value2 == ("FICTIONAL_UPDATED" if completed else "ORIGINAL"), "master_value")
    _require(daily.Range("B3").Value2 == ("FICTIONAL_REPLACEMENT" if completed else "ORIGINAL"), "therapist_value")
    if completed:
        _require(ledger.Cells(2, 1).Value2 == "FICTIONAL-CHANGE", "ledger_identity")
        _require(ledger.Cells(2, 10).Value2 == "ACTIVE", "ledger_status")
        _require(ledger.Cells(3, 1).Value2 is None, "duplicate_ledger")
        _require(book.Worksheets("DAILY_REPLACEMENT_FACTS").Cells(2, 1).Value2 == "FICTIONAL-R", "replacement_fact")
        _require(book.Worksheets("DAILY_INPUT").Cells(11, 4).Value2 == "Αναστολή θεραπείας", "suspension")
    else:
        _require(ledger.Cells(2, 1).Value2 is None, "premature_ledger")


def run(folder, *, excel_factory=None):
    raw = Path(folder)
    path = raw.resolve()
    _require(not raw.is_symlink() and not path.exists()
             and path.parent == (ROOT / "Excel" / "previews").resolve()
             and path.name.startswith(FOLDER_PREFIX), "new_fictional_directory_required")
    if excel_factory is None:
        _require(sys.platform == "win32", "windows_excel_required")
        import win32com.client
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")
    path.mkdir()
    target = path / "fictional-owned-stages.xlsm"
    good = path / "fictional-initial.tsv"
    bad = path / "fictional-initial-duplicate.tsv"
    repl = path / "fictional-replacement.tsv"
    change = ("CHANGE", "FICTIONAL-CHANGE", "2026-12-19", "therapist_absence",
              "FICTIONAL-T", "FICTIONAL THERAPIST", "ORIGINAL", "ABSENT", "FICTIONAL", "7")
    initial_patch = _patch("MASTER_SCHEDULE", "D5", "FICTIONAL_UPDATED")
    _payload(good, (change, initial_patch))
    _payload(bad, (change, initial_patch, change))
    _payload(repl, (
        ("REPLACEMENT", "FICTIONAL-R", "FICTIONAL-TARGET-1", "FICTIONAL-P",
         "FICTIONAL-T", "FICTIONAL-T2", "2026-12-19", "09:00", "FICTIONAL", "therapist", "ACTIVE"),
        ("SUSPENSION", "FICTIONAL-S", "FICTIONAL-TARGET-2", "FICTIONAL PATIENT",
         "10:00", "Αναστολή θεραπείας", "FICTIONAL"),
        _patch("THERAPIST_DAILY", "B3", "FICTIONAL_REPLACEMENT"),
    ))
    app = book = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 1  # only new fixture-created VBA; no external workbook
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.ScreenUpdating = False
        app.Visible = False
        book = app.Workbooks.Add()
        marker = book.Worksheets(1)
        marker.Name = "FICTIONAL_PROVENANCE"
        marker.Range("A1").Value2 = MARKER
        for name in ("DAILY_INPUT", "DAILY_CHANGE_LEDGER", "MASTER_SCHEDULE", "THERAPIST_DAILY"):
            book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count)).Name = name
        inp = book.Worksheets("DAILY_INPUT")
        inp.Range("B2").NumberFormat = "@"
        inp.Range("B2").Value2 = "19/12/2026"
        for col, value in enumerate(("ΑΣΘΕΝΗΣ", "ΟΛΗ ΗΜΕΡΑ", "ΩΡΑ", "ΚΑΤΑΣΤΑΣΗ"), 1):
            inp.Cells(10, col).Value2 = value
        ledger = book.Worksheets("DAILY_CHANGE_LEDGER")
        for col, value in enumerate(HEADERS, 1):
            ledger.Cells(1, col).Value2 = value
        ledger.Visible = 2
        ledger.Protect()
        book.Worksheets("MASTER_SCHEDULE").Range("D5").Value2 = "ORIGINAL"
        book.Worksheets("THERAPIST_DAILY").Range("B3").Value2 = "ORIGINAL"
        for name, code in zip(("modFictionalOwnedAction", "modFictionalOwnedReplacement"), build_fictional_modules()):
            module = book.VBProject.VBComponents.Add(1)
            module.Name = name
            module.CodeModule.AddFromString(code)
        book.SaveAs(str(target), FileFormat=52)
        baseline = file_sha256(target)
        print("FICTIONAL_BASELINE_SAVED=YES")
        _require(not bool(app.Run(f"'{book.Name}'!FictionalStageInitial", str(bad))), "duplicate_not_rejected")
        _verify_native(book, completed=False)
        _require(file_sha256(target) == baseline and bool(book.Saved), "invalid_payload_changed_book")
        print("DUPLICATE_MIXED_PAYLOAD_REJECTED=YES")
        _require(bool(app.Run(f"'{book.Name}'!FictionalStageInitial", str(good))), "initial_stage_failed")
        _require(file_sha256(target) == baseline, "initial_stage_saved")
        print("INITIAL_LEDGER_AND_PATCH_STAGED=YES")
        _require(bool(app.Run(f"'{book.Name}'!FictionalStageReplacement", str(repl))), "replacement_stage_failed")
        _require(file_sha256(target) == baseline, "replacement_stage_saved")
        _verify_native(book, completed=True)
        print("REPLACEMENT_SUSPENSION_AND_PATCH_STAGED=YES")
        book.Save()
        book.Close(SaveChanges=False)
        book = None
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if app is not None:
                app.Quit()
    before = file_sha256(target)
    try:
        app = excel_factory()
        app.AutomationSecurity = 3
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.Visible = False
        book = app.Workbooks.Open(str(target), UpdateLinks=0, ReadOnly=True, AddToMru=False)
        _require(bool(book.ReadOnly), "native_reopen_not_readonly")
        _verify_native(book, completed=True)
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if app is not None:
                app.Quit()
    _require(file_sha256(target) == before, "native_reopen_changed_bytes")
    return 0


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    try:
        run(parser.parse_args().output_dir)
    except Exception as exc:
        print("FICTIONAL_OWNED_STAGES_NATIVE=SAFETY_STOP")
        print("REASON_CODE=" + (str(exc) if isinstance(exc, FixtureError) else type(exc).__name__))
        print("PRESERVE_ALL_EVIDENCE=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("FICTIONAL_OWNED_STAGES_NATIVE=GREEN")
    print("NO_NESTED_SAVE=YES")
    print("PARENT_SAVE_AND_NATIVE_READONLY_REOPEN=GREEN")
    print("PRODUCTION_APPLY_INVOKED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
