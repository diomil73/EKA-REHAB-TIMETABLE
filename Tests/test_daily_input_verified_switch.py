from dataclasses import replace
from datetime import date, time
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

from rehab_core.models import Patient, Session
from rehab_excel.application_contract import DAILY_CHANGE_LEDGER_HEADERS
from rehab_excel.daily_input_applied_archive import APPLIED_SHEET, HEADERS as APPLIED_HEADERS
from rehab_excel.daily_input_day_switch import DailyInputDayDraft, DailyInputDaySwitchError, plan_open_day_switch
from rehab_excel.daily_input_draft_archive import ARCHIVE_SHEET, HEADERS as DRAFT_HEADERS, archive_rows
from rehab_excel.daily_input_reader import interpret_daily_input_grid
from rehab_excel.daily_input_verified_switch import verify_switch_inputs, verify_switch_storage_readback

DAY = date(2026, 10, 26)
NEXT = date(2026, 10, 27)


def scenario():
    today = DailyInputDayDraft(DAY, (("DEMO T1", "ΝΑΙ", None, None, "Άδεια", None),), ((None,) * 5,))
    tomorrow = DailyInputDayDraft(NEXT, ((None,) * 6,), (("DEMO P2", "ΝΑΙ", None, "ΑΠΩΝ", None),))
    today_draft = replace(today, patient_rows=(("DEMO P1", None, None, None, "partial"),))
    tomorrow_draft = replace(tomorrow, therapist_rows=(("DEMO T2", None, None, None, None, "partial"),))
    patients = [Patient("P1", "DEMO P1"), Patient("P2", "DEMO P2")]
    sessions = [Session("S1", "P1", "DEMO T1", DAY, time(8, 30)),
                Session("S2", "P2", "DEMO T2", NEXT, time(9))]
    ws = Workbook().active
    ws.title = "DAILY_CHANGE_LEDGER"
    ws.append(DAILY_CHANGE_LEDGER_HEADERS)
    for grid in (today, tomorrow):
        for c in interpret_daily_input_grid(grid, patients=patients, sessions=sessions).source_changes:
            ws.append((c.change_id, grid.service_date.isoformat(), c.change_type, c.subject_id,
                       c.display_name, "from", "to", c.reason, c.source_row, "ACTIVE", None, None))
    return today_draft, tomorrow_draft, (today, tomorrow), ws, patients, sessions


def arguments():
    current, target, applied, ledger, patients, sessions = scenario()
    plan = plan_open_day_switch(current=current, saved_drafts=(target,), expected_current_date=DAY,
                                target_date=NEXT, finalized_dates=())
    return dict(plan=plan, applied_grids=applied, ledger_sheet=ledger, patients=patients,
                sessions=sessions, therapist_names=(), replacement_record_dates=())


def workbook_for(expected):
    wb = Workbook()
    ws = wb.active
    ws.title = "DAILY_INPUT"
    ws["B2"] = expected.incoming.draft.service_date.isoformat()
    for header, headings, values in (
        (6, ("Θεραπευτής", "Όλη ημέρα", "Από", "Έως", "Αιτία", "Σχόλιο"), expected.incoming.draft.therapist_rows[0]),
        (11, ("Ασθενής", "Όλη ημέρα", "Ώρα", "Κατάσταση", "Σχόλιο"), expected.incoming.draft.patient_rows[0]),
    ):
        for col, value in enumerate(headings, 1):
            ws.cell(header, col, value)
        for col, value in enumerate(values, 1):
            ws.cell(header + 1, col, value)
    for name, area in (("PY_THERAPISTS", "A7"), ("PY_PATIENTS", "A12")):
        dv = DataValidation(type="list", formula1="=" + name)
        dv.add(area)
        ws.add_data_validation(dv)
    for name, headers, rows in ((ARCHIVE_SHEET, DRAFT_HEADERS, expected.draft_rows),
                                (APPLIED_SHEET, APPLIED_HEADERS, expected.applied_rows)):
        store = wb.create_sheet(name)
        store.sheet_state = "veryHidden"
        store.protection.sheet = True
        store.append(headers)
        for row in rows:
            store.append(row)
    return wb


def test_switch_preserves_both_drafts_but_projects_only_applied_inputs():
    args = arguments()
    verified = verify_switch_inputs(**args)
    assert verified.outgoing.has_unapplied_edits and verified.incoming.has_unapplied_edits
    assert verified.outgoing.applied_result.absences[0].subject_id == "DEMO T1"
    assert verified.incoming.applied_result.absences[0].subject_id == "P2"
    wb = workbook_for(verified)
    stream = BytesIO()
    wb.save(stream)
    wb.close()
    stream.seek(0)
    reopened = load_workbook(stream, data_only=False)
    try:
        verify_switch_storage_readback(reopened, verified)
    finally:
        reopened.close()


@pytest.mark.parametrize("case", ["outgoing-missing", "incoming-missing", "draft-missing", "ledger-mismatch"])
def test_missing_or_inconsistent_evidence_stops_switch(case):
    args = arguments()
    if case == "outgoing-missing":
        args["applied_grids"] = args["applied_grids"][1:]
    elif case == "incoming-missing":
        args["applied_grids"] = args["applied_grids"][:1]
    elif case == "draft-missing":
        args["plan"] = plan_open_day_switch(current=args["plan"].outgoing, saved_drafts=(),
            expected_current_date=DAY, target_date=NEXT, finalized_dates=())
    else:
        args["ledger_sheet"].delete_rows(3)
    with pytest.raises(DailyInputDaySwitchError):
        verify_switch_inputs(**args)


def test_fresh_day_initialization_is_explicit_and_checks_restored_history():
    args = arguments()
    new = date(2026, 10, 28)
    args["plan"] = plan_open_day_switch(current=args["plan"].outgoing, saved_drafts=(),
                                       expected_current_date=DAY, target_date=new, finalized_dates=())
    with pytest.raises(DailyInputDaySwitchError):
        verify_switch_inputs(**args)
    args["initialize_new_target"] = True
    actual = verify_switch_inputs(**args)
    assert actual.incoming.applied_grid == actual.incoming.draft
    assert not actual.incoming.applied_result.absences
    args["replacement_record_dates"] = (new,)
    with pytest.raises(DailyInputDaySwitchError):
        verify_switch_inputs(**args)
    args["replacement_record_dates"] = ()
    args["ledger_sheet"].append(("prior", new.isoformat(), "patient_absence", "P1", "DEMO P1",
                                 "from", "to", "reason", 12, "RESTORED", None, None))
    with pytest.raises(DailyInputDaySwitchError):
        verify_switch_inputs(**args)


@pytest.mark.parametrize("case", ["visible-date", "visible-grid", "draft-archive", "applied-archive", "protection"])
def test_post_save_mismatch_blocks_transaction(case):
    verified = verify_switch_inputs(**arguments())
    wb = workbook_for(verified)
    if case == "visible-date":
        wb["DAILY_INPUT"]["B2"] = DAY.isoformat()
    elif case == "visible-grid":
        wb["DAILY_INPUT"]["F7"] = "changed"
    elif case == "draft-archive":
        wb[ARCHIVE_SHEET].delete_rows(2)
    elif case == "applied-archive":
        wb[APPLIED_SHEET].delete_rows(2)
    else:
        wb[ARCHIVE_SHEET].protection.sheet = False
    try:
        with pytest.raises(DailyInputDaySwitchError):
            verify_switch_storage_readback(wb, verified)
    finally:
        wb.close()


def prepared_source(tmp_path):
    from rehab_excel.daily_input_verified_switch import SwitchDayContext, SwitchSourceContext

    args = arguments()
    verified = verify_switch_inputs(**args)
    wb = workbook_for(replace(verified, incoming=verified.outgoing))
    ledger = wb.create_sheet("DAILY_CHANGE_LEDGER")
    for row in args["ledger_sheet"].values:
        ledger.append(row)
    path = tmp_path / "synthetic.xlsm"
    wb.save(path)
    wb.close()
    sessions = args["sessions"]
    context = SwitchSourceContext(tuple(args["patients"]), (), frozenset(),
        SwitchDayContext(DAY, (), (sessions[0],), ()),
        SwitchDayContext(NEXT, (), (sessions[1],), ()))
    return path, context, verified


def test_source_bound_verified_preparation(tmp_path, monkeypatch):
    from hashlib import sha256
    from rehab_excel import daily_input_verified_switch as module

    path, context, verified = prepared_source(tmp_path)
    monkeypatch.setattr(module, "read_switch_source_context", lambda *args, **kwargs: context)
    before = path.read_bytes()
    actual = module.prepare_verified_open_day_switch(path, expected_current_date=DAY, target_date=NEXT, baseline_date=date(2026,1,5))
    assert actual.source_sha256 == sha256(before).hexdigest()
    assert actual.verified.applied_rows == verified.applied_rows
    assert actual.verified.draft_rows == verified.draft_rows
    assert path.read_bytes() == before


def test_source_bound_preparation_rejects_wrong_context(tmp_path, monkeypatch):
    from rehab_excel import daily_input_verified_switch as module

    path, context, _ = prepared_source(tmp_path)
    monkeypatch.setattr(module, "read_switch_source_context", lambda *args, **kwargs: replace(context, incoming=context.outgoing))
    with pytest.raises(DailyInputDaySwitchError, match="context"):
        module.prepare_verified_open_day_switch(path, expected_current_date=DAY, target_date=NEXT, baseline_date=date(2026,1,5))


def test_source_bound_preparation_rejects_missing_applied_archive(tmp_path, monkeypatch):
    from rehab_excel import daily_input_verified_switch as module

    path, context, _ = prepared_source(tmp_path)
    wb = load_workbook(path)
    del wb[APPLIED_SHEET]
    wb.save(path)
    wb.close()
    before = path.read_bytes()
    monkeypatch.setattr(module, "read_switch_source_context", lambda *args, **kwargs: context)
    with pytest.raises(DailyInputDaySwitchError, match="Missing applied archive"):
        module.prepare_verified_open_day_switch(path, expected_current_date=DAY, target_date=NEXT, baseline_date=date(2026,1,5))
    assert path.read_bytes() == before


def test_source_bound_preparation_rejects_concurrent_saved_edit(tmp_path, monkeypatch):
    from rehab_excel import daily_input_verified_switch as module

    path, context, _ = prepared_source(tmp_path)

    def concurrent_save(*args, **kwargs):
        wb = load_workbook(path)
        wb["DAILY_INPUT"]["F7"] = "late edit"
        wb.save(path)
        wb.close()
        return context

    monkeypatch.setattr(module, "read_switch_source_context", concurrent_save)
    with pytest.raises(DailyInputDaySwitchError, match="Source changed"):
        module.prepare_verified_open_day_switch(path, expected_current_date=DAY, target_date=NEXT, baseline_date=date(2026,1,5))


def test_switch_requires_explicit_baseline_before_reading_any_workbook(tmp_path):
    from rehab_excel.daily_input_verified_switch import prepare_verified_open_day_switch
    with pytest.raises(DailyInputDaySwitchError,match="baseline"):
        prepare_verified_open_day_switch(tmp_path/"missing.xlsm",expected_current_date=DAY,target_date=NEXT)


def test_two_dates_share_canonical_effective_recurrence_not_todays_old_rows(monkeypatch):
    from dataclasses import replace
    from rehab_core.models import BaseScheduleEntry
    from rehab_core.recurring_therapy_changes import RecurringTherapyChange
    from rehab_excel import daily_input_projection_preflight as canonical
    patient=Patient("P1","FICTIONAL")
    entry=BaseScheduleEntry("assignment:00000001","P1","ΦΘ",time(8,30),"Δε-Τρ","T1")
    event=RecurringTherapyChange(entry.base_entry_id,"P1",NEXT,new_therapist_id="T2",new_start_time=time(10))
    calls=[]
    monkeypatch.setattr(canonical,"read_unified_base_schedule",lambda path,patients:(entry,))
    monkeypatch.setattr(canonical,"bind_stable_assignment_ids",lambda path,entries,require_complete: entries)
    monkeypatch.setattr(canonical,"read_recurring_change_events",
        lambda path,entries,baseline_date:calls.append(baseline_date) or (event,))
    monkeypatch.setattr(canonical,"read_patient_exits",lambda path,patients:())
    baseline=date(2026,1,5)
    stable,events,exits,dated=canonical.read_dated_recurring_source(
        "fictional",patients=(patient,),baseline_date=baseline,service_dates=(DAY,NEXT))
    assert calls==[baseline]
    assert stable==(entry,) and events==(event,) and not exits
    assert dated[0][1]==(entry,)
    assert dated[1][1]==(replace(entry,therapist_id="T2",start_time=time(10)),)
    assert dated[0][2][0].therapist_id=="T1" and dated[0][2][0].start_time==time(8,30)
    assert dated[1][2][0].therapist_id=="T2" and dated[1][2][0].start_time==time(10)


def test_switch_classifies_existing_cover_issues_from_confirmed_not_draft(tmp_path,monkeypatch):
    from rehab_excel import daily_input_verified_switch as module
    from rehab_excel import daily_input_parent_replacement_reconciliation as reconcile
    path,context,verified=prepared_source(tmp_path)
    monkeypatch.setattr(module,"read_switch_source_context",lambda *a,**k:context)
    calls=[]
    def classify(*,existing,session_by_id,daily,base_entries):
        calls.append(daily)
        return ("fictional incoming conflict",) if daily.target_date==NEXT else ("fictional outgoing issue",)
    monkeypatch.setattr(reconcile,"collect_replacement_reconciliation_issues",classify)
    result=module.prepare_verified_open_day_switch(
        path,expected_current_date=DAY,target_date=NEXT,baseline_date=date(2026,1,5))
    assert calls==[verified.outgoing.applied_result,verified.incoming.applied_result]
    assert result.outgoing_reconciliation_issues==("fictional outgoing issue",)
    assert result.incoming_reconciliation_issues==("fictional incoming conflict",)
    with pytest.raises(DailyInputDaySwitchError,match="reconciliation"):
        result.require_incoming_reconciled()
    replace(result,incoming_reconciliation_issues=()).require_incoming_reconciled()


def test_parent_native_switch_storage_uses_actual_archive_workers_without_save(tmp_path,monkeypatch):
    from shutil import copyfile
    from types import SimpleNamespace
    from rehab_excel import daily_input_verified_switch as verified_module
    from rehab_excel import daily_input_parent_switch_storage as storage
    from rehab_excel.daily_input_journal import JOURNAL_SHEET,JOURNAL_HEADERS
    from rehab_excel.daily_input_applied_archive_native import _rows_from_native
    path,context,verified=prepared_source(tmp_path)
    wb=load_workbook(path)
    journal=wb.create_sheet(JOURNAL_SHEET)
    journal.append(JOURNAL_HEADERS)
    journal.protection.sheet=True
    journal.sheet_state="veryHidden"
    wb.save(path)
    wb.close()
    monkeypatch.setattr(verified_module,"read_switch_source_context",lambda *a,**k:context)
    plan=storage.prepare_parent_switch_storage(path,expected_current_date=DAY,target_date=NEXT,baseline_date=date(2026,1,5))
    live=tmp_path/"fictional-copy.xlsm"
    copyfile(path,live)
    class Cell:
        def __init__(self,value,book):
            self._value=value
            self.book=book
            self.NumberFormat="General"
            self.HasFormula=False
        @property
        def Value2(self):
            return self._value
        @Value2.setter
        def Value2(self,val):
            self._value=val[1:] if type(val) is str and val.startswith("'") else val
            self.book.Saved=False
        @property
        def Text(self):
            return str(self._value or "")
        def ClearContents(self):
            self.Value2=None
    class Sheet:
        def __init__(self,source,book):
            self.Name=source.title
            self.Visible=2 if source.sheet_state=="veryHidden" else -1
            self.ProtectContents=source.protection.sheet
            self.book=book
            self.cells={(c.row,c.column):Cell(c.value,book) for row in source.iter_rows() for c in row if c.value is not None}
        def Cells(self,r,c):
            return self.cells.setdefault((r,c),Cell(None,self.book))
        @property
        def UsedRange(self):
            return SimpleNamespace(Row=1,Column=1,Rows=SimpleNamespace(Count=max(r for (r,c),v in self.cells.items() if v.Value2 is not None)),
                                   Columns=SimpleNamespace(Count=5))
        def Unprotect(self):
            self.ProtectContents=False
        def Protect(self,**kwargs):
            self.ProtectContents=True
    class Book:
        ReadOnly=False
        Saved=True
        Date1904=False
        FullName=str(live)
        Application=SimpleNamespace(EnableEvents=True,ScreenUpdating=True)
        def __init__(self):
            source=load_workbook(path)
            self.sheets={ws.title:Sheet(ws,self) for ws in source.worksheets}
            source.close()
        def Worksheets(self,name):
            return self.sheets[name]
        def Save(self):
            pytest.fail("Nested Save")
    book=Book()
    monkeypatch.setattr(storage,"read_native_journal_rows",lambda ws:())
    old=path.read_bytes()
    storage.stage_parent_switch_storage(book,plan=plan)
    assert not book.Saved
    assert path.read_bytes()==live.read_bytes()==old
    assert _rows_from_native(book.Worksheets(ARCHIVE_SHEET),max_rows=10000,sheet_name=ARCHIVE_SHEET)==verified.draft_rows
    assert _rows_from_native(book.Worksheets(APPLIED_SHEET),max_rows=10000)==verified.applied_rows
    assert book.Worksheets("DAILY_INPUT").Cells(2,2).Value2==NEXT.strftime("%d/%m/%Y")
    assert book.Worksheets("DAILY_INPUT").Cells(7,1).Value2=="DEMO T2"
    assert book.Application.EnableEvents and book.Application.ScreenUpdating


def test_native_switch_literal_writer_never_reinterprets_formula_like_comment():
    from rehab_excel.daily_input_parent_switch_storage import _write_literal
    from openpyxl.utils.datetime import WINDOWS_EPOCH
    class Cell:
        HasFormula=False
        Text=""
        value=None
        @property
        def Value2(self):
            return self.value
        @Value2.setter
        def Value2(self,value):
            assert value.startswith("'")
            self.value=value[1:]
        def ClearContents(self):
            self.value=None
    cell=Cell()
    assert _write_literal(cell,"=NOT A FORMULA",WINDOWS_EPOCH)
    assert cell.Value2=="=NOT A FORMULA"
    assert not _write_literal(cell,"=NOT A FORMULA",WINDOWS_EPOCH)
    assert _write_literal(cell,None,WINDOWS_EPOCH)


def test_parent_projection_uses_confirmed_applied_not_partial_draft():
    from rehab_excel.daily_input_parent_switch_views import _states
    from rehab_excel.daily_input_verified_switch import SwitchDayContext
    from rehab_core.daily_state import DailySessionStatus
    args=arguments()
    checked=verify_switch_inputs(**args)
    ctx=SwitchDayContext(NEXT,(),(args["sessions"][1],),())
    result=_states(ctx,checked.incoming)
    assert result[0].status==DailySessionStatus.PATIENT_ABSENT
    assert checked.incoming.has_unapplied_edits


def test_switch_detects_infectious_border_under_robotic_fill(tmp_path):
    from openpyxl.styles import Border, Side, PatternFill
    from rehab_excel.daily_input_parent_switch_views import _existing_infectious_borders
    path=tmp_path/"fictional-styles.xlsx"
    wb=Workbook()
    ws=wb.active
    ws.title="THERAPIST_DAILY"
    ws["D8"].fill=PatternFill("solid",fgColor="FFF8CBAD")
    ws["D8"].border=Border(left=Side(style="thin",color="FFFFFF43"))
    ws["D9"].border=Border(left=Side(style="thin",color="FF000000"))
    wb.save(path)
    wb.close()
    assert _existing_infectious_borders(path,("D8","D9","D10"))==frozenset({"D8"})


def test_combined_candidate_scope_never_owns_replacements_or_other_date_history():
    from types import SimpleNamespace
    from rehab_excel.daily_input_switch_candidate import _allowed
    plan=SimpleNamespace(therapist_area=(7,8),patient_area=(11,12))
    views=SimpleNamespace(old_master_rows=(),new_master_rows=(),
        new_master_cells=(SimpleNamespace(address="D7"),),
        new_grid=SimpleNamespace(cells=(SimpleNamespace(cell="B8"),)))
    for sheet,address in (("DAILY_INPUT","B2"),("DAILY_INPUT","F7"),("DAILY_INPUT","E11"),
                          ("MASTER_SCHEDULE","D7"),("THERAPIST_DAILY","B8"),
                          (ARCHIVE_SHEET,"E2"),(APPLIED_SHEET,"A2")):
        assert _allowed(plan,views,sheet,address)
    for sheet,address in (("DAILY_INPUT","G7"),("DAILY_INPUT","F11"),("MASTER_SCHEDULE","E7"),
                          ("THERAPIST_DAILY","B9"),(ARCHIVE_SHEET,"A1"),(APPLIED_SHEET,"F2"),
                          ("DAILY_CHANGE_LEDGER","A2"),("REPLACEMENTS","A2"),("DAILY_STATISTICS","A2")):
        assert not _allowed(plan,views,sheet,address)
