"""Isolated native Excel date-switch candidate, never production promotion.

A separately verified fictional application XLSM is required. This is a new
one-owner storage+views transaction rehearsal: one Save on a fresh copy,
Close, independent read-only reopen, exact history and out-of-scope checks.
Failure preserves every file. No production Apply or VBA macro is executed.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from shutil import copyfileobj
import sys
import os

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

from .application_contract import assert_application_contract
from .authoritative_commit import file_sha256
from .daily_input_day_switch import DailyInputDaySwitchError
from .daily_input_applied_archive import APPLIED_SHEET, AppliedArchiveUpdate, decode_applied_rows
from .daily_input_applied_archive_native import _rows_from_native, verify_applied_archive_native_readonly
from .daily_input_draft_archive import ARCHIVE_SHEET
from .daily_input_full_rollback_audit import _package_members, _read_journal
from .daily_input_journal import JOURNAL_SHEET
from .daily_input_journal_sheet import read_native_journal_rows
from .daily_input_master_projection_native import verify_master_projection_native_readonly
from .daily_input_parent_applied_archive import _sheet_style_contract
from .daily_input_parent_switch_storage import prepare_parent_switch_storage, _require_live_form
from .daily_input_parent_switch_views import prepare_parent_switch_views, stage_parent_switch_with_views
from .daily_input_therapist_projection_native import verify_therapist_daily_native_readonly
from .daily_input_verified_switch import verify_switch_storage_readback
from .finalized_day_snapshots import read_finalized_day_snapshots
from .package_probe import WorkbookPackageProbe


def _allowed(plan,views,sheet,address):
    row,col=coordinate_to_tuple(address)
    if sheet in (ARCHIVE_SHEET,APPLIED_SHEET):
        return row>=2 and col<=5
    if sheet=="DAILY_INPUT":
        return ((row,col)==(2,2) or (plan.therapist_area[0]<=row<=plan.therapist_area[1] and col<=6)
                or (plan.patient_area[0]<=row<=plan.patient_area[1] and col<=5))
    if sheet=="THERAPIST_DAILY":
        return address in {x.cell for x in views.new_grid.cells}
    if sheet=="MASTER_SCHEDULE":
        rows={p.target_row for p in (*views.old_master_rows,*views.new_master_rows)}
        if views.old_master_rows==views.new_master_rows:
            return address in {x.address for x in views.new_master_cells}
        return row in rows and col<=views.status_column
    return False


def verify_switch_preserved_scope(source,candidate,*,plan,views):
    a,b=WorkbookPackageProbe(source),WorkbookPackageProbe(candidate)
    if a.sheet_names!=b.sheet_names:
        raise DailyInputDaySwitchError("Switch changed worksheet membership")
    for name in a.sheet_names:
        def outside(values):
            return {k:(type(v),v) for k,v in values.items() if not _allowed(plan,views,name,k)}
        if (outside(a.formula_cells(name))!=outside(b.formula_cells(name))
                or outside(a.error_cells(name))!=outside(b.error_cells(name))):
            raise DailyInputDaySwitchError("Switch changed out-of-scope formulas/errors")
        left,right=a.formula_cells(name),b.formula_cells(name)
        if outside({k:v for k,v in a.typed_cell_values(name).items() if k not in left})!=outside(
                {k:v for k,v in b.typed_cell_values(name).items() if k not in right}):
            raise DailyInputDaySwitchError("Switch changed out-of-scope literals")
    old=load_workbook(source,data_only=False,read_only=False,keep_vba=False)
    try:
        new=load_workbook(candidate,data_only=False,read_only=False,keep_vba=False)
        try:
            if old.defined_names!=new.defined_names or old.epoch!=new.epoch:
                raise DailyInputDaySwitchError("Switch changed names or date system")
            for name in old.sheetnames:
                x,y=old[name],new[name]
                if (x.sheet_state!=y.sheet_state or x.protection!=y.protection
                        or x.data_validations!=y.data_validations or x.merged_cells!=y.merged_cells
                        or x.defined_names!=y.defined_names):
                    raise DailyInputDaySwitchError("Switch changed worksheet structure")
                if ({k:v for k,v in _sheet_style_contract(x).items() if not _allowed(plan,views,name,k)}
                    != {k:v for k,v in _sheet_style_contract(y).items() if not _allowed(plan,views,name,k)}):
                    raise DailyInputDaySwitchError("Switch changed out-of-scope presentation")
            verify_switch_storage_readback(new,plan.prepared.verified)
        finally:
            new.close()
    finally:
        old.close()
    old_parts,_=_package_members(source,require_vba=True)
    new_parts,_=_package_members(candidate,require_vba=True)
    def protected(parts):
        return {k:v for k,v in parts.items() if (k.casefold().endswith((".bin",".vba"))
                or k.startswith(("xl/drawings/","xl/ctrlProps/","xl/activeX/","customUI/")))}
    if protected(old_parts)!=protected(new_parts):
        raise DailyInputDaySwitchError("Switch changed VBA or user interface resources")
    if _read_journal(candidate)!=plan.journal or read_finalized_day_snapshots(source)!=read_finalized_day_snapshots(candidate):
        raise DailyInputDaySwitchError("Switch changed operation/day-finalization history")


def _new_native_app():
    if sys.platform!="win32":
        raise DailyInputDaySwitchError("Native Excel on Windows is required")
    import win32com.client
    return win32com.client.DispatchEx("Excel.Application")


def _open_native(path, *, read_only, action, excel_factory=None):
    app=None
    workbook=None
    try:
        app=(excel_factory or _new_native_app)()
        app.AutomationSecurity=3
        app.Visible=False
        app.DisplayAlerts=False
        app.EnableEvents=False
        app.ScreenUpdating=False
        workbook=app.Workbooks.Open(str(path),UpdateLinks=0,ReadOnly=read_only)
        if bool(workbook.ReadOnly)!=read_only:
            raise DailyInputDaySwitchError("Native Excel did not respect requested copy access")
        return action(workbook)
    finally:
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
        finally:
            if app is not None:
                app.Quit()


@dataclass(frozen=True)
class VerifiedSwitchCandidate:
    output: Path
    source_sha256: str
    output_sha256: str
    master_rows: int
    therapist_cells: int


def build_fictional_switch_candidate(source,output,*,expected_current_date,target_date,baseline_date,
                                     initialize_new_target=False,old_approvals=(),new_approvals=(),
                                     excel_factory=None):
    """Produce a new independently verified candidate; never overwrite source."""
    raw_source,raw_output=Path(source),Path(output)
    if raw_source.is_symlink() or raw_output.is_symlink():
        raise DailyInputDaySwitchError("Symbolic link source/output refused")
    source=raw_source.resolve(strict=True)
    output=raw_output.resolve()
    if (source==output or output.exists() or source.parent!=output.parent
            or not source.parent.name.startswith("DIOMIL_SYNTHETIC_")
            or any(p.suffix.casefold()!=".xlsm" or not p.name.startswith("fictional-") for p in (source,output))):
        raise DailyInputDaySwitchError("Separate new fictional XLSM in isolated synthetic directory required")
    before=file_sha256(source)
    # Do NOT bypass the actual installed application contract.
    assert_application_contract(source)
    plan=prepare_parent_switch_storage(source,expected_current_date=expected_current_date,target_date=target_date,
                                       baseline_date=baseline_date,initialize_new_target=initialize_new_target)
    views=prepare_parent_switch_views(plan,old_approvals=old_approvals,new_approvals=new_approvals)
    if file_sha256(source)!=before:
        raise DailyInputDaySwitchError("Fictional source changed before copy")
    with source.open("rb") as src, output.open("xb") as dst:
        copyfileobj(src,dst)
        dst.flush()
        os.fsync(dst.fileno())
    if file_sha256(output)!=before or file_sha256(source)!=before:
        raise DailyInputDaySwitchError("Fictional candidate copy differs")
    def stage(book):
        stage_parent_switch_with_views(book,plan=plan,views=views)
        book.Save()
        if not bool(book.Saved):
            raise DailyInputDaySwitchError("Parent Save did not establish durable candidate")
    _open_native(output,read_only=False,action=stage,excel_factory=excel_factory)
    return verify_saved_switch_candidate(source,output,plan=plan,views=views,
                                         source_sha256=before,excel_factory=excel_factory)


def verify_saved_switch_candidate(source, output, *, plan, views, source_sha256,
                                  excel_factory=None):
    """Strict existing scope and independent native readbacks, without any Save."""
    source,output=Path(source),Path(output)
    before=source_sha256
    if (source.resolve()!=plan.source.resolve() or before!=plan.prepared.source_sha256
            or file_sha256(source)!=before):
        raise DailyInputDaySwitchError("Original switch source or plan changed")
    digest=file_sha256(output)
    verify_switch_preserved_scope(source,output,plan=plan,views=views)
    def storage_readback(book):
        _require_live_form(book,plan,plan.prepared.verified.incoming.draft)
        if (_rows_from_native(book.Worksheets(ARCHIVE_SHEET),max_rows=10000,sheet_name=ARCHIVE_SHEET)
                !=plan.prepared.verified.draft_rows
                or _rows_from_native(book.Worksheets(APPLIED_SHEET),max_rows=10000)!=plan.prepared.verified.applied_rows
                or read_native_journal_rows(book.Worksheets(JOURNAL_SHEET))!=plan.journal):
            raise DailyInputDaySwitchError("Independent native date storage readback mismatch")
    _open_native(output,read_only=True,action=storage_readback,excel_factory=excel_factory)
    master=verify_master_projection_native_readonly(
        output,expected_projection=views.new_master_rows,daily_cells=views.new_master_cells,excel_factory=excel_factory)
    therapist=verify_therapist_daily_native_readonly(
        output,expected_provider_headers=views.new_grid.provider_headers,
        expected_cells=views.new_grid.cells,excel_factory=excel_factory)
    archive=verify_applied_archive_native_readonly(
        output,expected_update=AppliedArchiveUpdate(decode_applied_rows(plan.applied_before),
                                                  decode_applied_rows(plan.prepared.verified.applied_rows)),
        excel_factory=excel_factory)
    assert_application_contract(output)
    if (file_sha256(output)!=digest or file_sha256(source)!=before
            or any(item.workbook_sha256!=digest for item in (master,therapist,archive))):
        raise DailyInputDaySwitchError("Candidate/source identity changed during independent reopen")
    return VerifiedSwitchCandidate(output,before,digest,master.projected_rows,therapist.checked_grid_cells)
