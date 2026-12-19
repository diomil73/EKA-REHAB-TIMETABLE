"""Native in-memory date switch storage worker for the parent transaction.

No Save, VBA, UI activation, promotion or day finalization. This worker may
only be used on a separate writable copy, alongside the incoming operational
projection rebuild. Draft literals and applied facts remain separate.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel, to_excel, WINDOWS_EPOCH, MAC_EPOCH

from .authoritative_commit import file_sha256
from .daily_input_applied_archive import APPLIED_SHEET, read_applied_archive, applied_archive_rows
from .daily_input_applied_archive_native import _rows_from_native
from .daily_input_draft_archive import ARCHIVE_SHEET, archive_rows, read_archive_sheet, capture_daily_input, _area
from .daily_input_day_switch import DailyInputDaySwitchError
from .daily_input_full_rollback_audit import _read_journal
from .daily_input_journal import JOURNAL_SHEET, decode_operation_journal
from .daily_input_journal_sheet import read_native_journal_rows
from .daily_input_parent_applied_archive import _stage_archive_rows
from .daily_input_reader import _parse_date
from .daily_input_verified_switch import PreparedVerifiedDaySwitch, prepare_verified_open_day_switch


@dataclass(frozen=True)
class ParentSwitchStoragePlan:
    source: Path
    baseline_date: date
    initialize_new_target: bool
    prepared: PreparedVerifiedDaySwitch = field(repr=False)
    draft_before: tuple = field(repr=False)
    applied_before: tuple = field(repr=False)
    journal: tuple = field(repr=False)
    therapist_area: tuple[int, int]
    patient_area: tuple[int, int]


def prepare_parent_switch_storage(source, *, expected_current_date, target_date,
                                  baseline_date, initialize_new_target=False):
    source = Path(source).resolve(strict=True)
    prepared = prepare_verified_open_day_switch(
        source, expected_current_date=expected_current_date, target_date=target_date,
        baseline_date=baseline_date, initialize_new_target=initialize_new_target,
    )
    prepared.require_incoming_reconciled()
    journal = _read_journal(source)
    history = decode_operation_journal(journal)
    if history and not history[-1].is_terminal:
        raise DailyInputDaySwitchError("An unfinished operation must be recovered or completed before date selection")
    wb = load_workbook(source, data_only=False, read_only=False, keep_vba=False)
    try:
        form=wb["DAILY_INPUT"]
        outgoing=capture_daily_input(form,parse_date=_parse_date)
        if archive_rows((outgoing,)) != archive_rows((prepared.verified.outgoing.draft,)):
            raise DailyInputDaySwitchError("Outgoing input changed before switch")
        draft_before=archive_rows(read_archive_sheet(wb[ARCHIVE_SHEET]))
        applied_before=applied_archive_rows(read_applied_archive(wb[APPLIED_SHEET]))
        therapist_area=_area(form,"PY_THERAPISTS")
        patient_area=_area(form,"PY_PATIENTS")
    finally:
        wb.close()
    if file_sha256(source)!=prepared.source_sha256:
        raise DailyInputDaySwitchError("Date switch source changed")
    return ParentSwitchStoragePlan(source,baseline_date,initialize_new_target,prepared,
                                   draft_before,applied_before,journal,therapist_area,patient_area)


def _literal(cell):
    if bool(cell.HasFormula) or str(cell.Text) in {
        "#REF!","#VALUE!","#N/A","#DIV/0!","#NAME?","#NUM!","#NULL!","#SPILL!","#CALC!"
    }:
        raise DailyInputDaySwitchError("Non-literal live input cell")
    return cell.Value2


def _native_scalar(value, epoch):
    if type(value) in (date,datetime,time):
        return to_excel(value,epoch=epoch)
    return value


def _same_native(a,b):
    if type(a) is bool or type(b) is bool:
        return type(a) is type(b) and a==b
    if isinstance(a,(int,float)) and isinstance(b,(int,float)):
        return abs(float(a)-float(b))<1e-10
    return type(a) is type(b) and a==b


def _date(value,epoch):
    if type(value) in (int,float):
        value=from_excel(value,epoch=epoch)
    return _parse_date(value)


def _require_live_form(workbook, plan, draft):
    ws=workbook.Worksheets("DAILY_INPUT")
    epoch=MAC_EPOCH if bool(workbook.Date1904) else WINDOWS_EPOCH
    if _date(_literal(ws.Cells(2,2)),epoch)!=draft.service_date:
        raise DailyInputDaySwitchError("Live selected date differs")
    for area,rows in ((plan.therapist_area,draft.therapist_rows),(plan.patient_area,draft.patient_rows)):
        if area[1]-area[0]+1!=len(rows):
            raise DailyInputDaySwitchError("Live form shape differs")
        for r,values in enumerate(rows,area[0]):
            for c,value in enumerate(values,1):
                if not _same_native(_literal(ws.Cells(r,c)),_native_scalar(value,epoch)):
                    raise DailyInputDaySwitchError("Live literal input grid differs")
    return ws,epoch


def _write_literal(cell,value,epoch):
    val=_native_scalar(value,epoch)
    if _same_native(_literal(cell),val):
        return False
    if val is None:
        cell.ClearContents()
    elif type(val) is str:
        # Excel must not parse a comment, code, name, or numeric-looking
        # input as a formula/date/number. Preserve its existing cell format.
        cell.Value2="'"+val
    else:
        cell.Value2=val
    if not _same_native(_literal(cell),val):
        raise DailyInputDaySwitchError("Excel failed exact literal input round trip")
    return True


def stage_parent_switch_storage(workbook, *, plan):
    """Write both archives and the visible raw form on an existing parent copy.

    All prechecks run before the first write. A subsequent failure is not
    a reason to retry or save; the enclosing parent retains the failed copy.
    """
    if type(plan) is not ParentSwitchStoragePlan:
        raise DailyInputDaySwitchError("Exact parent switch storage plan required")
    prev=plan.prepared.verified.outgoing.draft
    next_day=plan.prepared.verified.incoming.draft
    if prepare_parent_switch_storage(
        plan.source,expected_current_date=prev.service_date,target_date=next_day.service_date,
        baseline_date=plan.baseline_date,initialize_new_target=plan.initialize_new_target,
    )!=plan:
        raise DailyInputDaySwitchError("Stale switch plan")
    live=Path(str(workbook.FullName)).resolve(strict=True)
    if (bool(workbook.ReadOnly) or not bool(workbook.Saved) or live.samefile(plan.source)
            or file_sha256(live)!=plan.prepared.source_sha256):
        raise DailyInputDaySwitchError("Separate exact writable saved parent copy required")
    if read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET))!=plan.journal:
        raise DailyInputDaySwitchError("Live journal changed before switch")
    ws,epoch=_require_live_form(workbook,plan,prev)
    if (_rows_from_native(workbook.Worksheets(ARCHIVE_SHEET),max_rows=10000,sheet_name=ARCHIVE_SHEET)!=plan.draft_before
            or _rows_from_native(workbook.Worksheets(APPLIED_SHEET),max_rows=10000)!=plan.applied_before):
        raise DailyInputDaySwitchError("Live archive differs before switch")
    # Form protection is respected: if the layout prevents a write, abort
    # rather than changing/unlocking the visible sheet.
    app=workbook.Application
    events,updating=app.EnableEvents,app.ScreenUpdating
    changed=[]
    try:
        app.EnableEvents=False
        app.ScreenUpdating=False
        _stage_archive_rows(workbook,sheet_name=ARCHIVE_SHEET,before=plan.draft_before,
                            after=plan.prepared.verified.draft_rows)
        _stage_archive_rows(workbook,sheet_name=APPLIED_SHEET,before=plan.applied_before,
                            after=plan.prepared.verified.applied_rows)
        for area,rows in ((plan.therapist_area,next_day.therapist_rows),(plan.patient_area,next_day.patient_rows)):
            for r,values in enumerate(rows,area[0]):
                for c,value in enumerate(values,1):
                    if _write_literal(ws.Cells(r,c),value,epoch):
                        changed.append((r,c))
        old_date=_literal(ws.Cells(2,2))
        value=next_day.service_date.strftime("%d/%m/%Y") if type(old_date) is str else next_day.service_date
        _write_literal(ws.Cells(2,2),value,epoch)
        _require_live_form(workbook,plan,next_day)
        if (read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET))!=plan.journal
                or file_sha256(live)!=plan.prepared.source_sha256
                or file_sha256(plan.source)!=plan.prepared.source_sha256):
            raise DailyInputDaySwitchError("Switch storage persisted or altered prior source/journal")
        return tuple(changed)
    finally:
        app.ScreenUpdating=updating
        app.EnableEvents=events
