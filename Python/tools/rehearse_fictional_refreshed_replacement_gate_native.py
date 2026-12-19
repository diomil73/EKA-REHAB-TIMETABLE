"""Native fictional refresh rehearsal: old covers vs a new dated specialty clock.

Seeds only isolated test copies; no operational Apply, restore decision, journal
authority, or promotion. Reuses the verified full-app return without reinstalling.
"""
from __future__ import annotations
import argparse
from dataclasses import replace
from datetime import time
from pathlib import Path
from shutil import copyfile
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools.build_fictional_open_day_application_native import TODAY, TOMORROW, PT, OT, PATIENT
from rehab_core.models import ReplacementAssignment
from rehab_core.patient_schedule import validate_daily_replacement_patient_slot
from rehab_excel.application_contract import assert_application_contract, DAILY_CHANGE_LEDGER_HEADERS
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_applied_archive import APPLIED_SHEET, applied_archive_rows
from rehab_excel.daily_input_applied_archive_native import _rows_from_native
from rehab_excel.daily_input_day_switch import DailyInputDaySwitchError
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_parent_applied_archive import _stage_archive_rows
from rehab_excel.daily_input_parent_switch_storage import prepare_parent_switch_storage
from rehab_excel.daily_input_reader import interpret_daily_input_grid
from rehab_excel.daily_input_switch_candidate import _open_native
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_input_verified_switch import prepare_verified_open_day_switch
from rehab_excel.daily_replacement_facts import (
    SHEET_NAME as FACTS, HEADERS as FACT_HEADERS, build_daily_replacement_fact_rows,
    read_daily_replacement_fact_rows,
)
from rehab_excel.recurring_change_event_source import SHEET_NAME as EVENTS, HEADERS as EVENT_HEADERS

COVER = "FICTIONAL PT COVER"
OLD_TIME = time(10, 0)
ALTERNATIVE_TIME = time(10, 45)


def require(ok, label):
    if not ok:
        raise RuntimeError(label)


def prepared(path):
    return prepare_verified_open_day_switch(path, expected_current_date=TODAY,
        target_date=TOMORROW, baseline_date=TODAY)


def native_rows(book, name, headers, rows):
    ws = book.Worksheets(name)
    for row, values in enumerate((headers, *rows), 1):
        for col, expected in enumerate(values, 1):
            cell = ws.Cells(row, col)
            require(not bool(cell.HasFormula), "unexpected_formula_" + name)
            require((cell.Value2 or None) == (expected or None), "native_value_" + name)


def seed_table(book, name, headers, rows, *, existing_required=False):
    names = {str(ws.Name) for ws in book.Worksheets}
    exists = name in names
    require(exists or not existing_required, "fixture_missing_" + name)
    ws = book.Worksheets(name) if exists else book.Worksheets.Add(
        After=book.Worksheets(book.Worksheets.Count))
    if not exists:
        ws.Name = name
    protected = bool(ws.ProtectContents)
    if protected:
        ws.Unprotect()
    try:
        if exists:
            native_rows(book, name, headers, ())
            last = int(ws.UsedRange.Row) + int(ws.UsedRange.Rows.Count) - 1
            require(last <= 10000, "fixture_table_bound_" + name)
            if last >= 2:
                values = ws.Range(ws.Cells(2, 1), ws.Cells(last, len(headers))).Value2
                require(all(value is None for row in values for value in row), "nonempty_fixture_" + name)
        else:
            for col, value in enumerate(headers, 1):
                ws.Cells(1, col).Value2 = value
        for row, values in enumerate(rows, 2):
            for col, value in enumerate(values, 1):
                if value is not None:
                    cell = ws.Cells(row, col)
                    if isinstance(value, str):
                        cell.NumberFormat = "@"
                    cell.Value2 = value
        ws.Visible = 2
    finally:
        if protected or name in ("DAILY_CHANGE_LEDGER", FACTS):
            ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
    if name in ("DAILY_CHANGE_LEDGER", FACTS):
        require(bool(ws.ProtectContents) and int(ws.Visible) == 2, "private_fixture_table_" + name)
    native_rows(book, name, headers, rows)


def run(source, output):
    previews = (ROOT / "Excel" / "previews").resolve()
    require(source.is_file() and not source.is_symlink() and source.resolve().parent.parent == previews
        and source.parent.name.startswith("DIOMIL_SYNTHETIC_OPEN_DAY_")
        and source.name.startswith("fictional-return-reconstructed-")
        and source.suffix == ".xlsm", "verified_return_path_required")
    require(output.parent.resolve() == previews and output.name.startswith("DIOMIL_SYNTHETIC_REFRESH_")
        and not output.exists(), "fresh_output_required")
    source = source.resolve()
    _require_fictional_marker(source)
    assert_application_contract(source)
    original_hash = file_sha256(source)
    initial = prepared(source)
    require(not _read_journal(source), "unexpected_journal")
    require(not initial.outgoing_reconciliation_issues and not initial.incoming_reconciliation_issues,
        "unexpected_initial_issue")
    require(len(initial.context.patients) == 1 and initial.context.patients[0].patient_id == "DEMO-P1"
        and initial.context.patients[0].display_name == PATIENT
        and initial.context.therapist_names == (PT,), "unexpected_fixture_identity")
    require(not initial.context.replacement_record_dates, "unexpected_existing_cover")
    days = (initial.context.outgoing, initial.context.incoming)
    views = (initial.verified.outgoing, initial.verified.incoming)
    applied, ledger, covers = [], [], []
    for day, view in zip(days, views, strict=True):
        require(len(day.sessions) == 2 and {s.therapist_id for s in day.sessions} == {PT, OT},
            "unexpected_sessions")
        require(not view.applied_result.source_changes, "expected_blank_applied")
        target = next(s for s in day.sessions if s.therapist_id == PT)
        validate_daily_replacement_patient_slot(entries=day.base_entries, target_session=target,
            replacement_time=OLD_TIME)
        blank = view.applied_grid
        grid = replace(blank, therapist_rows=((PT, "ΝΑΙ", None, None, "FICTIONAL ABSENCE", None),
            *blank.therapist_rows[1:]))
        result = interpret_daily_input_grid(grid, patients=initial.context.patients,
            sessions=day.sessions, therapist_names=(PT, COVER), allow_empty=False)
        require(len(result.source_changes) == 1 and len(result.absences) == 1, "fixture_absence")
        applied.append(grid)
        c = result.source_changes[0]
        ledger.append((c.change_id, day.service_date.isoformat(), c.change_type, c.subject_id,
            c.display_name, None, None, c.reason, c.source_row, "ACTIVE", None, None))
        covers.append(ReplacementAssignment("fictional-cover-" + day.service_date.isoformat(),
            target.session_id, target.patient_id, PT, COVER, day.service_date, OLD_TIME, "FICTIONAL COVER"))
    old_archive = applied_archive_rows(tuple(v.applied_grid for v in views))
    new_archive = applied_archive_rows(tuple(applied))
    fact_rows = build_daily_replacement_fact_rows(covers, sessions=tuple(s for day in days for s in day.sessions))
    fact_values = tuple((f.replacement_id, f.target_session_id, f.patient_id, f.original_therapist_id,
        f.replacement_therapist_id, f.replacement_date.isoformat(), f.replacement_time.strftime("%H:%M"),
        f.reason, f.provider_kind.value, f.status) for f in fact_rows)

    output.mkdir()
    baseline = output / "fictional-covers-before-refresh.xlsm"
    refreshed = output / "fictional-covers-after-refresh.xlsm"
    copyfile(source, baseline)
    print("STAGE=SEED_TWO_DATE_FICTIONAL_APPLIED_FACTS", flush=True)
    def stage(book):
        ws = book.Worksheets("SETTINGS")
        require(ws.Range("A3").Value2 is None, "cover_roster_slot_not_empty")
        protected = bool(ws.ProtectContents)
        if protected:
            ws.Unprotect()
        ws.Range("A3").Value2 = COVER
        if protected:
            ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
        _stage_archive_rows(book, sheet_name=APPLIED_SHEET, before=old_archive, after=new_archive)
        seed_table(book, "DAILY_CHANGE_LEDGER", DAILY_CHANGE_LEDGER_HEADERS, tuple(ledger), existing_required=True)
        seed_table(book, FACTS, FACT_HEADERS, fact_values)
        book.Save()
        require(bool(book.Saved), "baseline_save")
    _open_native(baseline, read_only=False, action=stage)

    def verify_native(book):
        require(book.Worksheets("SETTINGS").Range("A3").Value2 == COVER, "native_cover_roster")
        require(_rows_from_native(book.Worksheets(APPLIED_SHEET), max_rows=10000,
            sheet_name=APPLIED_SHEET) == new_archive, "native_applied_archive")
        native_rows(book, "DAILY_CHANGE_LEDGER", DAILY_CHANGE_LEDGER_HEADERS, tuple(ledger))
        native_rows(book, FACTS, FACT_HEADERS, fact_values)
    def check(path):
        digest = file_sha256(path)
        _open_native(path, read_only=True, action=verify_native)
        require(file_sha256(path) == digest, "native_readonly_changed")
        require(read_daily_replacement_fact_rows(path) == fact_rows, "fact_history_differs")
        require(not _read_journal(path), "fixture_must_not_create_journal")
        candidate = prepared(path)
        require(candidate.verified.outgoing.draft == views[0].draft
            and candidate.verified.incoming.draft == views[1].draft, "drafts_changed")
        require(candidate.verified.outgoing.applied_grid == applied[0]
            and candidate.verified.incoming.applied_grid == applied[1], "applied_evidence_changed")
        require(candidate.context.outgoing.replacements == (covers[0],)
            and candidate.context.incoming.replacements == (covers[1],), "covers_changed")
        return candidate
    before = check(baseline)
    require(not before.outgoing_reconciliation_issues and not before.incoming_reconciliation_issues,
        "valid_cover_before_refresh")
    prepare_parent_switch_storage(baseline, expected_current_date=TODAY, target_date=TOMORROW, baseline_date=TODAY)
    print("BOTH_PREVIOUS_COVERS_VALID=GREEN", flush=True)
    baseline_hash = file_sha256(baseline)

    # A dated change in the recurring specialty source; do not overwrite the old day.
    ot = next(e for e in before.context.incoming.base_entries if e.therapist_id == OT)
    require(ot.start_time == time(9, 15), "unexpected_old_OT_clock")
    event = ("change:fictional-ot-refresh", ot.base_entry_id, ot.patient_id,
        TOMORROW.isoformat(), None, OLD_TIME.strftime("%H:%M"), None, "FICTIONAL MORNING REFRESH")
    copyfile(baseline, refreshed)
    print("STAGE=NATIVE_DATED_OTHER_SPECIALTY_REFRESH", flush=True)
    def stage_refresh(book):
        seed_table(book, EVENTS, EVENT_HEADERS, (event,))
        book.Save()
        require(bool(book.Saved), "refresh_save")
    _open_native(refreshed, read_only=False, action=stage_refresh)
    digest = file_sha256(refreshed)
    _open_native(refreshed, read_only=True,
        action=lambda book: native_rows(book, EVENTS, EVENT_HEADERS, (event,)))
    after = check(refreshed)
    require(after.context.outgoing == before.context.outgoing and not after.outgoing_reconciliation_issues,
        "previous_date_changed")
    new_ot = next(e for e in after.context.incoming.base_entries if e.base_entry_id == ot.base_entry_id)
    require(new_ot.start_time == OLD_TIME, "refresh_not_effective")
    issues = after.incoming_reconciliation_issues
    require(len(issues) == 1 and issues[0].replacement_id == covers[1].replacement_id
        and issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",), "expected_exact_conflict")
    print("OLD_DATE_UNCHANGED=GREEN")
    print("REFRESHED_OTHER_SPECIALTY_CLOCK=GREEN")
    print("EXISTING_TOMORROW_COVER_CONFLICT=GREEN", flush=True)

    try:
        prepare_parent_switch_storage(refreshed, expected_current_date=TODAY,
            target_date=TOMORROW, baseline_date=TODAY)
    except DailyInputDaySwitchError as exc:
        require(str(exc) == "Incoming applied programme needs existing replacement reconciliation",
            "different_switch_rejection")
    else:
        raise RuntimeError("unreconciled_switch_was_not_blocked")
    target = next(s for s in after.context.incoming.sessions if s.therapist_id == PT)
    try:
        validate_daily_replacement_patient_slot(entries=after.context.incoming.base_entries,
            target_session=target, replacement_time=OLD_TIME)
    except ValueError:
        pass
    else:
        raise RuntimeError("stale_cover_clock_still_allowed")
    validate_daily_replacement_patient_slot(entries=after.context.incoming.base_entries,
        target_session=target, replacement_time=ALTERNATIVE_TIME)
    # Separate branch from the same before-refresh evidence: a same-day change,
    # then a dated return to the original specialty clock tomorrow. The outgoing
    # issue must be retained, without corrupting the unaffected incoming cover.
    intraday = output / "fictional-covers-intraday-refresh.xlsm"
    today_event = ("change:fictional-ot-intraday", ot.base_entry_id, ot.patient_id,
        TODAY.isoformat(), None, OLD_TIME.strftime("%H:%M"), None, "FICTIONAL INTRADAY REFRESH")
    reset_event = ("change:fictional-ot-reset", ot.base_entry_id, ot.patient_id,
        TOMORROW.isoformat(), None, "09:15", None, "FICTIONAL TOMORROW CLOCK")
    copyfile(baseline, intraday)
    print("STAGE=NATIVE_INTRADAY_REFRESH", flush=True)
    def stage_intraday(book):
        seed_table(book, EVENTS, EVENT_HEADERS, (today_event, reset_event))
        book.Save()
        require(bool(book.Saved), "intraday_save")
    _open_native(intraday, read_only=False, action=stage_intraday)
    intraday_hash = file_sha256(intraday)
    _open_native(intraday, read_only=True,
        action=lambda book: native_rows(book, EVENTS, EVENT_HEADERS, (today_event, reset_event)))
    current = check(intraday)
    require(current.context.incoming == before.context.incoming and not current.incoming_reconciliation_issues,
        "unaffected_tomorrow_changed")
    current_issues = current.outgoing_reconciliation_issues
    require(len(current_issues) == 1 and current_issues[0].replacement_id == covers[0].replacement_id
        and current_issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",), "intraday_exact_conflict")
    switch = prepare_parent_switch_storage(intraday, expected_current_date=TODAY,
        target_date=TOMORROW, baseline_date=TODAY)
    require(switch.prepared.outgoing_reconciliation_issues == current_issues
        and not switch.prepared.incoming_reconciliation_issues, "outgoing_issue_lost")
    print("INTRADAY_COVER_CONFLICT_RETAINED=GREEN")
    print("UNAFFECTED_TOMORROW_COVER_PRESERVED=GREEN")
    require(file_sha256(source) == original_hash and file_sha256(baseline) == baseline_hash
        and file_sha256(refreshed) == digest and file_sha256(intraday) == intraday_hash, "evidence_changed")
    print("UNRECONCILED_DATE_SWITCH_BLOCKED=GREEN")
    print("STALE_CLOCK_REJECTED_BY_CANONICAL_PATIENT_RULE=GREEN")
    print("ALTERNATIVE_CLOCK_PATIENT_RULE_ONLY=GREEN")
    print("DRAFT_APPLIED_AND_COVER_HISTORY_PRESERVED=GREEN")
    print("ORIGINAL_RETURN_UNCHANGED=YES")
    print("FICTIONAL_REFRESH_RECONCILIATION_GATE=GREEN")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--verified-return", type=Path, required=True)
    parser.add_argument("--confirm-fictional-only", action="store_true", required=True)
    args = parser.parse_args()
    output = ROOT / "Excel" / "previews" / ("DIOMIL_SYNTHETIC_REFRESH_" + uuid4().hex[:12])
    try:
        run(args.verified_return, output)
    except Exception:
        print("FICTIONAL_REFRESH_RECONCILIATION_GATE=SAFETY_STOP")
        traceback.print_exc()
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR=" + str(output))
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("REPLACEMENT_REPLAN_OR_RESTORE_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
