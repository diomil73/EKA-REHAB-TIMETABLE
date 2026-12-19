"""Native in-memory date switch: storage and both operational projections.

Projection expectations originate only from the last confirmed incoming input,
not from unfinished draft cells. This candidate component does not install UI,
authorize a transaction, promote a workbook or record attendance/finalization.
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from pathlib import Path

from openpyxl import load_workbook

from rehab_core.daily_state import DailySessionStatus, build_daily_session_states
from rehab_core.models import ReplacementProviderKind

from .authoritative_commit import file_sha256
from .daily_input_day_switch import DailyInputDaySwitchError
from .daily_input_parent_switch_storage import ParentSwitchStoragePlan, stage_parent_switch_storage, _require_live_form
from .daily_input_parent_restore_views import _require_live_grid
from .daily_input_projection_preflight import _provider_roster, _provider_headers, _validate_shared_slot_approvals
from .daily_input_therapist_projection_expected import build_therapist_daily_expected_grid
from .daily_input_master_projection_readback import verify_master_projection_saved_readback
from .daily_preview_composer import compose_outpatient_daily_plan
from .master_projection import build_master_projection
from .master_projection_writer import Win32ComMasterProjectionBackend
from .master_daily_projection import build_master_daily_cells, stage_master_daily_cells
from .master_daily_overlay import _find_status_column
from .native_excel import Win32ComExcelBackend
from .patient_centric_preview import (
    _group_entries, _provider_cell, _line_runs, _merge_roles, _existing_roles, _INFECTIOUS_RGB,
    render_base_slot, build_patient_centric_preview_plan,
)
from .reader import read_settings
from .student_registry import read_students
from .writeback import CellPatch, WriteIntent, build_write_plan


@dataclass(frozen=True)
class SwitchViews:
    old_master_rows: tuple = field(repr=False)
    new_master_rows: tuple = field(repr=False)
    old_master_cells: tuple = field(repr=False)
    new_master_cells: tuple = field(repr=False)
    new_master_base: tuple = field(repr=False)
    status_column: int
    old_grid: object = field(repr=False)
    new_grid: object = field(repr=False)
    therapist_patches: object = field(repr=False)
    old_approvals: tuple = field(repr=False)
    new_approvals: tuple = field(repr=False)


def _states(day, verified):
    result=verified.applied_result
    if day.service_date!=result.target_date:
        raise DailyInputDaySwitchError("Projection date differs from confirmed input date")
    return tuple(build_daily_session_states(day.sessions,absences=result.absences,
        cancellations=result.cancellations,replacements=day.replacements,target_date=day.service_date))


def _existing_infectious_borders(source, addresses):
    """Detect yellow edges independently of fill (robotic/outpatient can mask it)."""
    wb=load_workbook(source,data_only=False,read_only=False,keep_vba=False)
    try:
        ws=wb["THERAPIST_DAILY"]
        return frozenset(address for address in addresses if any(
            edge is not None and edge.style is not None and edge.color is not None
            and edge.color.type=="rgb" and edge.color.rgb in _INFECTIOUS_RGB
            for edge in (ws[address].border.left,ws[address].border.right,
                         ws[address].border.top,ws[address].border.bottom)))
    finally:
        wb.close()


def _complete_grid_patches(source, *, day, states, grid, patients, students, labels):
    """Reuse the exact renderer, including style-only changes and blank slots."""
    overlays={}
    if any(s.status!=DailySessionStatus.ACTIVE for s in states):
        plan=build_patient_centric_preview_plan(
            source,base_entries=day.base_entries,states=states,sessions=day.sessions,
            patients=patients,students=students,provider_labels=labels,rebuild_multi_member_groups=True,
        ).write_plan
        overlays={p.cell:p for p in plan.patches}
    base={}
    roles={}
    existing_roles=_existing_roles(source)
    existing_borders=_existing_infectious_borders(source,(item.cell for item in grid.cells))
    patient_map={p.patient_id:p for p in patients}
    student_map={s.student_id:s for s in students}
    for (provider,clock),entries in _group_entries(day.base_entries).items():
        address=_provider_cell(source,provider,clock,provider_kind=ReplacementProviderKind.THERAPIST,
                               provider_labels=labels,students=student_map,target_date=day.service_date)
        if address in base:
            raise DailyInputDaySwitchError("Ambiguous recurring provider slot")
        base[address]=render_base_slot(provider,clock,entries,patient_map)
        role=(None,None)
        for entry in entries:
            role=_merge_roles(role,robotic=entry.robotic,infectious=patient_map[entry.patient_id].infectious)
        roles[address]=role
    sessions={session.session_id:session for session in day.sessions}
    for state in states:
        if state.status!=DailySessionStatus.REPLACED:
            continue
        session=sessions[state.session_id]
        address=_provider_cell(source,state.effective_therapist_id,state.effective_time,
                               provider_kind=state.effective_provider_kind or ReplacementProviderKind.THERAPIST,
                               provider_labels=labels,students=student_map,target_date=day.service_date)
        roles[address]=_merge_roles(roles.get(address,(None,None)),robotic=session.robotic,
                                    infectious=patient_map[state.patient_id].infectious)
    patches=[]
    for item in grid.cells:
        if item.cell in overlays:
            patch=overlays[item.cell]
        elif item.cell in base:
            render=base[item.cell]
            patch=CellPatch("THERAPIST_DAILY",item.cell,render.text,wrap_text=True,
                            min_font_size=10,text_runs=_line_runs(render.lines))
        else:
            patch=CellPatch("THERAPIST_DAILY",item.cell,intent=WriteIntent.CLEAR)
        if (patch.value or None)!=(item.value or None):
            raise DailyInputDaySwitchError("Switch patch differs from independent complete therapist grid")
        fill,border=roles.get(item.cell,(None,None))
        previous_fill,previous_border=existing_roles.get(item.cell,(None,None))
        if (previous_border or item.cell in existing_borders) and not border:
            # No verified neutral therapist-border template is available here.
            # Never carry a stale infectious marker or invent its replacement.
            raise DailyInputDaySwitchError("Incoming slot requires verified neutral infectious-border restoration")
        if fill is None and previous_fill is not None:
            fill="clear_fill"
        patch=replace(patch,fill_role=fill,border_role=border)
        patches.append(patch)
    plan=compose_outpatient_daily_plan(
        build_write_plan(source,patches),states=states,patients=patients,
        provider_labels=labels,students=students,
    )
    # Existing outpatient cleanup must not erase a newly determined robotic
    # or infectious base role at the same slot.
    plan=build_write_plan(source,[
        replace(p,fill_role=roles[p.cell][0])
        if p.fill_role=="clear_fill" and roles.get(p.cell,(None,None))[0] is not None else p
        for p in plan.patches
    ])
    expected={(p.sheet,p.cell) for p in patches}
    if {(p.sheet,p.cell) for p in plan.patches}!=expected or len(plan.patches)!=126:
        raise DailyInputDaySwitchError("Complete switch projection escaped exact 126-cell grid")
    return plan


def prepare_parent_switch_views(plan, *, old_approvals=(), new_approvals=()):
    if type(plan) is not ParentSwitchStoragePlan:
        raise DailyInputDaySwitchError("Exact parent switch storage plan required")
    plan.prepared.require_incoming_reconciled()
    source=plan.source
    if file_sha256(source)!=plan.prepared.source_sha256:
        raise DailyInputDaySwitchError("Switch source changed")
    old,new=plan.prepared.context.outgoing,plan.prepared.context.incoming
    patients=plan.prepared.context.patients
    settings=read_settings(source)
    students=tuple(read_students(source))
    _,labels=_provider_roster(settings,students)
    headers=_provider_headers(source)
    def view(day,verified,approvals):
        states=_states(day,verified)
        master=tuple(build_master_projection(source,patients=patients,target_date=day.service_date))
        args=dict(service_date=day.service_date,projection=master,entries=day.base_entries,
                  patients=patients,provider_labels=labels)
        cells=build_master_daily_cells(source,states=states,
            stable_entries=getattr(plan.prepared.context, 'stable_entries', ()) or None,**args)
        base=build_master_daily_cells(source,states=(),**args)
        grid=build_therapist_daily_expected_grid(
            source,service_date=day.service_date,expected_provider_headers=headers,
            base_entries=day.base_entries,sessions=day.sessions,states=states,
            patients=patients,students=students,provider_labels=labels,
        )
        _validate_shared_slot_approvals(grid.expected_assignments,approvals,service_date=day.service_date)
        return master,cells,base,grid,states
    a,old_cells,_,old_grid,_=view(old,plan.prepared.verified.outgoing,old_approvals)
    b,new_cells,new_base,new_grid,states=view(new,plan.prepared.verified.incoming,new_approvals)
    verify_master_projection_saved_readback(source,expected_projection=a,daily_cells=old_cells)
    # A changed patient roster uses the existing complete MASTER writer,
    # never a guessed row mapping. The old grid is still validated live.
    patches=_complete_grid_patches(source,day=new,states=states,grid=new_grid,
                                   patients=patients,students=students,labels=labels)
    if file_sha256(source)!=plan.prepared.source_sha256:
        raise DailyInputDaySwitchError("Source changed during view planning")
    return SwitchViews(a,b,old_cells,new_cells,new_base,_find_status_column(source),
                       old_grid,new_grid,patches,old_approvals,new_approvals)


def stage_parent_switch_with_views(workbook, *, plan, views):
    """Stage both date storage and the canonical projections, without Save."""
    if type(views) is not SwitchViews or prepare_parent_switch_views(
        plan,old_approvals=views.old_approvals,new_approvals=views.new_approvals,
    )!=views:
        raise DailyInputDaySwitchError("Stale switch projection plan")
    _require_live_grid(workbook,views.old_grid)
    app=workbook.Application
    events,updating=app.EnableEvents,app.ScreenUpdating
    try:
        app.EnableEvents=False
        app.ScreenUpdating=False
        stage_parent_switch_storage(workbook,plan=plan)
        before=views.old_master_cells
        if views.old_master_rows!=views.new_master_rows:
            Win32ComMasterProjectionBackend().apply_to_workbook(workbook,views.new_master_rows)
            ws=workbook.Worksheets("MASTER_SCHEDULE")
            # Full base writer clears/rebuilds formulas, but existing rows
            # may carry a prior daily strike; clear only the owned cells.
            for item in views.new_master_base:
                ws.Cells(item.row,item.column).Font.Strikethrough=False
            before=views.new_master_base
        stage_master_daily_cells(workbook,before=before,after=views.new_master_cells,
                                 projection=views.new_master_rows,status_column=views.status_column)
        backend=Win32ComExcelBackend()
        ws=workbook.Worksheets("THERAPIST_DAILY")
        for patch in views.therapist_patches.patches:
            cell=ws.Range(patch.cell)
            cell.Font.Strikethrough=False
            cell.Font.Italic=False
            cell.Font.Color=backend.palette.default_black
            backend._apply_patch(workbook,patch)
        _require_live_grid(workbook,views.new_grid)
        _require_live_form(workbook,plan,plan.prepared.verified.incoming.draft)
        if bool(workbook.Saved) or file_sha256(Path(str(workbook.FullName)))!=plan.prepared.source_sha256:
            raise DailyInputDaySwitchError("Unexpected persistence during switch projection stage")
    finally:
        app.ScreenUpdating=updating
        app.EnableEvents=events
