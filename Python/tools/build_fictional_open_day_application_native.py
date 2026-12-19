"""Build the real canonical application from a fresh fictional seed, then rehearse open-day switching.

No input workbook accepted. All patient/provider data are newly invented.
Existing installer stages are reused, never mocked. This is not a production
Apply or a positive journal authorization. Retain the output folder on failure.
"""
from __future__ import annotations

import argparse
from dataclasses import replace
from datetime import date
from pathlib import Path
from shutil import copyfile
import subprocess
import sys
import traceback

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT/"Python"))

from openpyxl import load_workbook
from tools.build_synthetic_patient_entry_scheduling_native import create_fictional_xlsx
from tools.build_unified_preview import STEPS, _verify_final_workbook
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.layout_contract import MASTER_SCHEDULE_HEADERS, THERAPIST_DAILY_BLOCKS, THERAPIST_DAILY_TIMES
from rehab_excel.stable_recurring_ids import REGISTRY_SHEET, REGISTRY_HEADERS, bind_stable_assignment_ids
from rehab_excel.reader import read_base_schedule, read_settings
from rehab_excel.patient_registry_source import read_patient_registry
from rehab_excel.daily_input_reader import _parse_date
from rehab_excel.daily_input_draft_archive import ARCHIVE_SHEET, HEADERS as DRAFT_HEADERS, archive_rows, capture_daily_input, _area
from rehab_excel.daily_input_applied_archive import APPLIED_SHEET, HEADERS as APPLIED_HEADERS, applied_archive_rows
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.daily_input_verified_switch import read_switch_source_context
from rehab_excel.daily_input_projection_preflight import _provider_headers, _provider_roster
from rehab_excel.daily_input_therapist_projection_expected import build_therapist_daily_expected_grid
from rehab_excel.daily_input_parent_switch_views import _complete_grid_patches, prepare_parent_switch_views
from rehab_excel.daily_input_parent_switch_storage import prepare_parent_switch_storage, _write_literal
from rehab_excel.daily_input_switch_candidate import _open_native, build_fictional_switch_candidate
from rehab_excel.native_excel import Win32ComExcelBackend
from rehab_excel.master_projection_writer import refresh_master_projection_in_place
from rehab_excel.master_toolbar_vba import finalize_user_navigation
from rehab_excel.master_visual_style import apply_master_visual_style_in_place
from rehab_core.daily_state import build_daily_session_states
from rehab_excel.student_registry import read_students
from openpyxl.utils.datetime import WINDOWS_EPOCH, MAC_EPOCH

TODAY=date(2026,11,23)
TOMORROW=date(2026,11,24)
PT="FICTIONAL PT"
OT="FICTIONAL OT"
PATIENT="FICTIONAL PATIENT A"


def _require(condition, code):
    if not condition:
        raise RuntimeError(code)


def create_seed(path):
    """Reuse the reviewed fictional patient-entry schema before any VBA exists."""
    _require(not path.exists(),"seed_already_exists")
    create_fictional_xlsx(path)
    wb=load_workbook(path)
    try:
        settings=wb["SETTINGS"]
        settings.cell(1,10,"OCCUPATIONAL_THERAPISTS")
        settings["A2"]=PT
        settings["H2"]="A01"
        settings["J2"]=OT
        for row,clock in enumerate(THERAPIST_DAILY_TIMES,2):
            settings.cell(row,2,clock.strftime("%H:%M"))
            settings.cell(row,3,clock.strftime("%H:%M"))
        settings["D2"]="Δε-Τρ"
        settings["E2"]="ΦΘ"
        settings["E3"]="Εργο"
        settings["F2"]="παρών"
        settings["G2"]="ΝΑΙ"
        settings["G3"]="ΟΧΙ"
        for name in ("PATIENTS","PATIENT_PLANNER"):
            ws=wb[name]
            for col,heading in enumerate(("PatientID","Θάλαμος","Ασθενής","Μολυσματικός","Κατάσταση"),1):
                ws.cell(1,col,heading)
        wb["PATIENTS"].append(["DEMO-P1","A01",PATIENT,"Ο","παρών","Εσωτερικός",None,"FICTIONAL DOCTOR"])
        planner=wb["PATIENT_PLANNER"]
        planner.append(["DEMO-P1","A01",PATIENT,"Ο","παρών"])
        for header,value in {
            "ΦΘ_Ώρα":THERAPIST_DAILY_TIMES[0],"ΦΘ_Ημέρες":"Δε-Τρ","ΦΘ_Θεραπευτής":PT,
            "Εργο_Ώρα":THERAPIST_DAILY_TIMES[1],"Εργο_Ημέρες":"Δε-Τρ","Εργο_Θεραπευτής":OT,
        }.items():
            col=next(c.column for c in planner[1] if c.value==header)
            planner.cell(2,col,value)
        ids=wb.create_sheet(REGISTRY_SHEET)
        ids.append(REGISTRY_HEADERS)
        ids.append(["assignment:fictionalPT1","DEMO-P1","ΦΘ"])
        ids.append(["assignment:fictionalOT1","DEMO-P1","Εργο"])
        for address,header in MASTER_SCHEDULE_HEADERS.items():
            wb["MASTER_SCHEDULE"][address]=header
        grid=wb["THERAPIST_DAILY"]
        for header,first,last in THERAPIST_DAILY_BLOCKS:
            for row,clock in zip(range(first,last+1),THERAPIST_DAILY_TIMES,strict=True):
                grid.cell(row,1,clock)
            if header==1:
                grid.cell(header,2,PT)
                grid.cell(header,3,OT)
        marker=wb["_DIOMIL_SYNTHETIC_PROVENANCE"]
        marker["A1"]="DIOMIL_FICTIONAL_OPEN_DAY_V1"
        wb.save(path)
    finally:
        wb.close()
    patients=read_patient_registry(path)
    entries=bind_stable_assignment_ids(path,tuple(read_base_schedule(path)))
    settings=read_settings(path)
    _require(len(patients)==1 and patients[0].display_name==PATIENT,"seed_patient_identity")
    _require(len(entries)==2 and {e.therapist_id for e in entries}=={PT,OT},"seed_schedule_identity")
    _require(settings.therapist_names==(PT,) and settings.occupational_therapist_names==(OT,),"seed_provider_roster")


def _make_xlsm(seed, destination):
    import win32com.client
    app=book=None
    try:
        app=win32com.client.DispatchEx("Excel.Application")
        app.AutomationSecurity=3
        app.EnableEvents=False
        app.DisplayAlerts=False
        app.Visible=False
        book=app.Workbooks.Open(str(seed),UpdateLinks=0,ReadOnly=True)
        book.SaveAs(str(destination),FileFormat=52)
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if app is not None:
                app.Quit()


def _archive(book,name,headers,rows):
    ws=book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
    ws.Name=name
    for col,value in enumerate(headers,1):
        ws.Cells(1,col).Value2=value
    for row,values in enumerate(rows,2):
        for col,value in enumerate(values,1):
            cell=ws.Cells(row,col)
            if col in (1,4,5):
                cell.NumberFormat="@"
            cell.Value2=value
    ws.Protect(DrawingObjects=True,Contents=True,Scenarios=True)
    ws.Visible=2


def _initialize_source(application,source):
    """Explicit blank first-install evidence; never infer or import applied history."""
    assert_application_contract(application)
    wb=load_workbook(application,data_only=False,keep_vba=False)
    try:
        _require(not any(n in wb.sheetnames for n in (ARCHIVE_SHEET,APPLIED_SHEET)),"archive_already_exists")
        _require(not any(any(c.value is not None for c in row) for row in
                         wb["DAILY_CHANGE_LEDGER"].iter_rows(min_row=2,max_col=12)),
                 "unexpected_prior_ledger")
        form=wb["DAILY_INPUT"]
        blank=capture_daily_input(form,parse_date=_parse_date)
        _require(blank.service_date==TODAY and not any(
            x is not None for row in (*blank.therapist_rows,*blank.patient_rows) for x in row),"nonempty_initial_form")
        area=_area(form,"PY_THERAPISTS")
        tomorrow_blank=blank.empty_for(TOMORROW)
        today_draft=replace(blank,therapist_rows=((PT,None,None,None,None,"FICTIONAL TODAY DRAFT"),*blank.therapist_rows[1:]))
        tomorrow_draft=replace(tomorrow_blank,therapist_rows=((PT,None,None,None,None,"FICTIONAL TOMORROW DRAFT"),*tomorrow_blank.therapist_rows[1:]))
    finally:
        wb.close()
    _require(not _read_journal(application),"unexpected_prior_journal")
    context=read_switch_source_context(application,TODAY,TOMORROW,baseline_date=TODAY)
    _require(len(context.outgoing.sessions)==2 and len(context.incoming.sessions)==2
             and not context.outgoing.replacements and not context.incoming.replacements,"baseline_schedule_or_history")
    settings=read_settings(application)
    students=tuple(read_students(application))
    _,labels=_provider_roster(settings,students)
    day=context.outgoing
    states=tuple(build_daily_session_states(day.sessions,target_date=TODAY))
    grid=build_therapist_daily_expected_grid(application,service_date=TODAY,expected_provider_headers=_provider_headers(application),
        base_entries=day.base_entries,sessions=day.sessions,states=states,patients=context.patients,students=students,provider_labels=labels)
    patches=_complete_grid_patches(application,day=day,states=states,grid=grid,patients=context.patients,students=students,labels=labels)
    digest=file_sha256(application)
    _require(not source.exists(),"source_already_exists")
    copyfile(application,source)
    _require(file_sha256(source)==digest,"initial_source_copy")
    def stage(book):
        _archive(book,ARCHIVE_SHEET,DRAFT_HEADERS,archive_rows((tomorrow_draft,)))
        _archive(book,APPLIED_SHEET,APPLIED_HEADERS,applied_archive_rows((blank,tomorrow_blank)))
        form=book.Worksheets("DAILY_INPUT")
        epoch=MAC_EPOCH if bool(book.Date1904) else WINDOWS_EPOCH
        for col,value in enumerate(today_draft.therapist_rows[0],1):
            _write_literal(form.Cells(area[0],col),value,epoch)
        backend=Win32ComExcelBackend()
        for patch in patches.patches:
            backend._apply_patch(book,patch)
        book.Save()
        _require(bool(book.Saved),"baseline_not_saved")
    _open_native(source,read_only=False,action=stage)
    _require(file_sha256(application)==digest,"installed_application_changed")
    assert_application_contract(source)
    plan=prepare_parent_switch_storage(source,expected_current_date=TODAY,target_date=TOMORROW,baseline_date=TODAY)
    _require(plan.prepared.verified.outgoing.draft==today_draft and plan.prepared.verified.incoming.draft==tomorrow_draft,
             "initial_draft_readback")
    _require(plan.prepared.verified.outgoing.applied_grid==blank and plan.prepared.verified.incoming.applied_grid==tomorrow_blank,
             "initial_applied_readback")
    prepare_parent_switch_views(plan)


def run(folder):
    folder=Path(folder)
    _require(sys.platform=="win32","windows_excel_required")
    _require(not folder.is_symlink() and not folder.exists() and
             folder.resolve().parent==(ROOT/"Excel"/"previews").resolve() and
             folder.name.startswith("DIOMIL_SYNTHETIC_OPEN_DAY_"),"fresh_synthetic_directory_required")
    folder=folder.resolve()
    folder.mkdir()
    seed=folder/"fictional-seed.xlsx"
    current=folder/"fictional-seed.xlsm"
    print("STAGE=FICTIONAL_SEED",flush=True)
    create_seed(seed)
    _make_xlsm(seed,current)
    for index,(label,tool) in enumerate(STEPS,1):
        output=folder/f"fictional-install-{index:02}.xlsm"
        args=[sys.executable,str(ROOT/"Python"/"tools"/tool),"--source",str(current),"--output",str(output)]
        if tool=="preview_daily_input_sheet.py":
            args.extend(("--date",TODAY.isoformat()))
        print(f"STAGE=CANONICAL_INSTALL_{index:02}",flush=True)
        digest=file_sha256(current)
        # Keep each canonical stage's actual stdout/stderr in the new evidence directory.
        with (folder/f"install-{index:02}.log").open("xb") as log:
            completed=subprocess.run(args,cwd=ROOT,stdout=log,stderr=subprocess.STDOUT)
        _require(file_sha256(current)==digest,"installer_source_changed")
        _require(completed.returncode==0 and output.exists(),f"canonical_install_{index:02}_failed")
        current=output
    print("STAGE=MASTER_AND_NAVIGATION",flush=True)
    application=folder/"fictional-application.xlsm"
    copyfile(current,application)
    refresh_master_projection_in_place(application)
    finalize_user_navigation(application)
    apply_master_visual_style_in_place(application)
    _verify_final_workbook(application)
    print("CANONICAL_APPLICATION_CONTRACT=GREEN",flush=True)
    print("STAGE=INITIALIZE_OPEN_DAY_SOURCE",flush=True)
    source=folder/"fictional-open-day-source.xlsm"
    _initialize_source(application,source)
    print("STAGE=TODAY_TO_TOMORROW",flush=True)
    outward=folder/"fictional-tomorrow.xlsm"
    first=build_fictional_switch_candidate(source,outward,expected_current_date=TODAY,target_date=TOMORROW,baseline_date=TODAY)
    print("STAGE=TOMORROW_TO_TODAY",flush=True)
    returned=folder/"fictional-returned.xlsm"
    second=build_fictional_switch_candidate(outward,returned,expected_current_date=TOMORROW,target_date=TODAY,baseline_date=TODAY)
    _require(second.source_sha256==first.output_sha256 and file_sha256(source)==first.source_sha256,"roundtrip_identity")
    print("FICTIONAL_FULL_APPLICATION_ROUNDTRIP=GREEN")
    print("DRAFT_APPLIED_SEPARATION=GREEN")
    print("MASTER_AND_THERAPIST_NATIVE_REOPEN=GREEN")


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir",type=Path,required=True)
    args=parser.parse_args()
    before_exists=args.output_dir.exists()
    try:
        run(args.output_dir)
    except Exception as exc:
        print("FICTIONAL_FULL_APPLICATION_ROUNDTRIP=SAFETY_STOP")
        print("ERROR_CLASS="+type(exc).__name__)
        # Save an exact local traceback only in a newly created fictional folder.
        folder=args.output_dir
        if (not before_exists and folder.is_dir() and not folder.is_symlink()
                and folder.resolve().parent==(ROOT/"Excel"/"previews").resolve()
                and folder.name.startswith("DIOMIL_SYNTHETIC_OPEN_DAY_")):
            try:
                with (folder/"failure.log").open("x",encoding="utf-8") as log:
                    traceback.print_exc(file=log)
                print("FAILURE_DETAIL_LOG=failure.log")
            except OSError:
                print("FAILURE_DETAIL_LOG=UNAVAILABLE")
        print("PRESERVE_OUTPUT_DIRECTORY=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("PRODUCTION_APPLY_INVOKED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
