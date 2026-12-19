"""Parent-owned selective restore projection stage.

The restore plan, checkpoint and full therapist expectation are independent
inputs. Restore only selected replacement history and its impacted views.
No save or authorization; parent owns recovery if a stage fails.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from rehab_core.daily_state import DailySessionStatus
from rehab_core.models import ReplacementProviderKind

from .authoritative_commit import file_sha256
from .daily_input_parent_replacement_reconciliation import (
    _require_checkpoint, _read_native_history, _native_literal,
    prepare_parent_replacement_restore, build_parent_restored_projection_expectations,
    stage_parent_replacement_restore, ParentReplacementReconciliationError,
)
from .daily_input_journal import JOURNAL_SHEET
from .daily_input_journal_sheet import read_native_journal_rows
from .daily_replacement_facts import SHEET_NAME, _parse_date
from .daily_input_projection_preflight import _provider_roster
from .daily_input_master_projection_readback import verify_master_projection_saved_readback
from .master_daily_overlay import _find_status_column
from .master_daily_projection import build_master_daily_cells, stage_master_daily_cells
from .patient_centric_preview import (
    _group_entries, _provider_cell, _line_runs,
    render_base_slot, build_patient_centric_preview_plan,
)
from .daily_preview_composer import compose_outpatient_daily_plan
from .native_excel import Win32ComExcelBackend
from .writeback import CellPatch, WriteIntent, build_write_plan
from .layout_contract import THERAPIST_DAILY_BLOCKS, THERAPIST_DAILY_TIMES
from .daily_input_therapist_projection_readback import _clock, _name


@dataclass(frozen=True)
class ParentRestoreViews:
    expectations: object
    master_before: tuple
    master_after: tuple
    master_status_column: int
    therapist_plan: object


def prepare_parent_restore_views(checkpoint, *, plan):
    facts = _require_checkpoint(checkpoint)
    expected = build_parent_restored_projection_expectations(checkpoint, plan=plan)
    source = checkpoint.checkpoint_path
    _, labels = _provider_roster(facts.settings, facts.students)
    common = dict(base_entries=facts.effective_base_entries, sessions=facts.sessions,
                  patients=facts.patients, students=facts.students, provider_labels=labels)
    master_args = dict(service_date=facts.service_date, projection=facts.expected_projection,
                       entries=facts.effective_base_entries, patients=facts.patients, provider_labels=labels)
    dated_args = dict(master_args, stable_entries=facts.stable_base_entries) if getattr(facts, 'recurring_changes', ()) else master_args
    before = build_master_daily_cells(source, states=facts.states, **dated_args)
    after = build_master_daily_cells(source, states=expected.states, **dated_args)
    # Initial legacy stage may have projected canonical MASTER formulas only.
    # Accept either independently derived exact contract, not arbitrary cells.
    base = build_master_daily_cells(source, states=(), **master_args)
    try:
        verify_master_projection_saved_readback(
            source, expected_projection=facts.expected_projection, daily_cells=before,
        )
    except Exception:
        verify_master_projection_saved_readback(
            source, expected_projection=facts.expected_projection, daily_cells=base,
        )
        before = base
    status_column = _find_status_column(source)

    old_preview = build_patient_centric_preview_plan(source, states=facts.states, **common)
    selected_targets = {row.target_session_id for row in plan.before_rows
                        if row.replacement_id in plan.selected_ids}
    affected = set(expected.changed_therapist_cells)
    # Include source/destination even when rendered text happens to be equal.
    selected_bindings = [b for b in old_preview.bindings if b.session_id in selected_targets]
    if {b.session_id for b in selected_bindings} != selected_targets:
        raise ParentReplacementReconciliationError("Missing selected prior therapist binding")
    for binding in selected_bindings:
        affected.add(binding.original_cell)
        if binding.effective_cell:
            affected.add(binding.effective_cell)
    overlay_patches = ()
    if any(s.status != DailySessionStatus.ACTIVE for s in expected.states):
        overlay_patches = build_patient_centric_preview_plan(
            source, states=expected.states, **common,
        ).write_plan.patches
    overlays = {p.cell: p for p in overlay_patches}

    student_map = {s.student_id: s for s in facts.students}
    patient_map = {p.patient_id: p for p in facts.patients}
    base_by_cell = {}
    for (provider, clock), entries in _group_entries(facts.effective_base_entries).items():
        address = _provider_cell(source, provider, clock, provider_kind=ReplacementProviderKind.THERAPIST,
                                 provider_labels=labels, students=student_map, target_date=facts.service_date)
        if address in affected:
            if address in base_by_cell:
                raise ParentReplacementReconciliationError("Ambiguous base therapist slot")
            base_by_cell[address] = render_base_slot(provider, clock, entries, patient_map)
    values = {item.cell: item.value for item in expected.therapist_grid.cells}
    patches = []
    for address in sorted(affected):
        if address not in values:
            raise ParentReplacementReconciliationError("Restore therapist cell outside exact grid")
        if address in overlays:
            patch = overlays[address]
        elif address in base_by_cell:
            render = base_by_cell[address]
            patch = CellPatch("THERAPIST_DAILY", address, render.text,
                              wrap_text=True, min_font_size=10, text_runs=_line_runs(render.lines))
        else:
            patch = CellPatch("THERAPIST_DAILY", address, intent=WriteIntent.CLEAR)
        if (patch.value or None) != (values[address] or None):
            raise ParentReplacementReconciliationError("Restore patch differs from independent complete grid")
        patches.append(patch)
    composed = compose_outpatient_daily_plan(
        build_write_plan(source, patches), states=expected.states, patients=facts.patients,
        provider_labels=labels, students=facts.students,
    )
    # Only the impacted cells are ours; preserve other outpatient presentations.
    therapist_plan = build_write_plan(source, [p for p in composed.patches if p.cell in affected])
    _require_checkpoint(checkpoint)
    return ParentRestoreViews(expected, before, after, status_column, therapist_plan)


def _require_live_grid(workbook, grid):
    ws = workbook.Worksheets("THERAPIST_DAILY")
    index = 0
    for header, first, last in THERAPIST_DAILY_BLOCKS:
        for col in range(2, 11):
            cell = ws.Cells(header, col)
            if bool(cell.HasFormula):
                raise ParentReplacementReconciliationError("Live therapist header formula")
            actual = str(cell.Value2 or "").strip()
            expected = grid.provider_headers[index]
            if (bool(actual) != bool(expected) or actual and _name(actual) != _name(expected)):
                raise ParentReplacementReconciliationError("Live therapist header changed")
            index += 1
        for row, clock in zip(range(first, last + 1), THERAPIST_DAILY_TIMES, strict=True):
            cell = ws.Cells(row, 1)
            if bool(cell.HasFormula) or _clock(cell.Value2) != clock:
                raise ParentReplacementReconciliationError("Live therapist clock changed")
    for item in grid.cells:
        cell = ws.Range(item.cell)
        if bool(cell.HasFormula) or (cell.Value2 or None) != (item.value or None):
            raise ParentReplacementReconciliationError("Live therapist grid differs from independent expectation")


def stage_parent_restore_with_views(workbook, *, checkpoint, plan, views):
    """Same open workbook; ledger plus MASTER plus affected therapist cells.

    This is still a noninstalled component. Any exception requires the parent
    to preserve evidence and recover the complete operation, not retry writes.
    """
    if prepare_parent_restore_views(checkpoint, plan=plan) != views:
        raise ParentReplacementReconciliationError("Stale restore projection plan")
    facts = _require_checkpoint(checkpoint)
    _require_live_grid(workbook, facts.expected_therapist_grid)
    app = workbook.Application
    events, updating = app.EnableEvents, app.ScreenUpdating
    try:
        app.EnableEvents = False
        app.ScreenUpdating = False
        stage_parent_replacement_restore(workbook, checkpoint=checkpoint, plan=plan)
        master_changed = stage_master_daily_cells(
            workbook, before=views.master_before, after=views.master_after,
            projection=facts.expected_projection, status_column=views.master_status_column,
        )
        backend = Win32ComExcelBackend()
        ws = workbook.Worksheets("THERAPIST_DAILY")
        for patch in views.therapist_plan.patches:
            cell = ws.Range(patch.cell)
            # Old cover notes must not leave the original patient italic/struck
            # or color a newly empty destination. Reapply canonical text runs.
            cell.Font.Strikethrough = False
            cell.Font.Italic = False
            cell.Font.Color = backend.palette.default_black
            backend._apply_patch(workbook, patch)
        _require_live_grid(workbook, views.expectations.therapist_grid)
        if (_read_native_history(workbook.Worksheets(SHEET_NAME))[1] != plan.after_rows
                or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != checkpoint.prior_rows
                or _parse_date(_native_literal(workbook.Worksheets("DAILY_INPUT"), 2, 2), row=2) != plan.service_date
                or bool(workbook.Saved) or bool(workbook.ReadOnly)
                or file_sha256(Path(str(workbook.FullName))) != plan.snapshot_sha256):
            raise ParentReplacementReconciliationError("Parent restore projection stage changed source identity")
        _require_checkpoint(checkpoint)
        return master_changed
    finally:
        app.ScreenUpdating = updating
        app.EnableEvents = events


def capture_parent_restored_checkpoint(workbook, *, checkpoint, plan, views, evidence_root,
                                       source_excel_factory=None, input_ledger_excel_factory=None,
                                       master_excel_factory=None, therapist_excel_factory=None,
                                       journal_excel_factory=None, fictional_exact_vba_reconstruction=False):
    """Parent captures the staged state and independently verifies before replanning.

    The retained facts/grid/MASTER contract come from the old authenticated
    input plus explicit restore selection. The new checkpoint is never used
    to invent the expected business facts. It remains PREPARED and non-authorizing.
    """
    from dataclasses import replace
    from uuid import uuid4
    from .daily_input_parent_initial_checkpoint import VerifiedParentInitialCheckpoint, _bind_same_initial_facts
    from .daily_input_full_rollback_audit import _package_members, _read_journal
    from .daily_input_projection_preflight import build_daily_input_projection_preflight
    from .daily_input_projection_preflight_native import verify_daily_input_projection_preflight_native_readonly
    from .daily_replacement_facts import read_daily_replacement_fact_rows
    from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly

    if prepare_parent_restore_views(checkpoint, plan=plan) != views:
        raise ParentReplacementReconciliationError("Stale restored view expectations")
    facts = _require_checkpoint(checkpoint)
    live = Path(str(workbook.FullName)).resolve(strict=True)
    root = Path(evidence_root)
    if (root.is_symlink() or not root.is_dir() or live.samefile(checkpoint.prepared_snapshot)
            or live.samefile(checkpoint.checkpoint_path) or bool(workbook.Saved) or bool(workbook.ReadOnly)
            or file_sha256(live) != plan.snapshot_sha256
            or _read_native_history(workbook.Worksheets(SHEET_NAME))[1] != plan.after_rows
            or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != checkpoint.prior_rows):
        raise ParentReplacementReconciliationError("Live restored workbook not bound to parent PREPARED state")
    _require_live_grid(workbook, views.expectations.therapist_grid)
    folder = root.resolve(strict=True) / ("restored-checkpoint-" + uuid4().hex)
    folder.mkdir(exist_ok=False)
    saved = folder / "restored-staged.xlsm"
    workbook.SaveCopyAs(str(saved))
    digest = file_sha256(saved)
    if (file_sha256(live) != plan.snapshot_sha256 or bool(workbook.Saved)
            or _read_journal(saved) != checkpoint.prior_rows
            or read_daily_replacement_fact_rows(saved, include_restored=True) != plan.after_rows):
        raise ParentReplacementReconciliationError("Restored checkpoint history or live source changed")
    old_parts, _ = _package_members(checkpoint.checkpoint_path, require_vba=True)
    new_parts, _ = _package_members(saved, require_vba=True)
    binary = {n: v for n, v in old_parts.items() if n.casefold().endswith((".bin", ".vba"))}
    if binary != {n: v for n, v in new_parts.items() if n.casefold().endswith((".bin", ".vba"))}:
        if fictional_exact_vba_reconstruction is not True:
            raise ParentReplacementReconciliationError("Restored checkpoint binary resources changed")
        # Narrow, explicit fictional rehearsal only. Keep the native witness
        # and restore exact original VBA bytes in a distinct package; the
        # original independent history, source, MASTER and therapist gates
        # below still have to pass on that exact final package.
        from .daily_input_switch_vba_reconstruction import (
            _require_fictional_marker, verify_vba_only_resource_drift,
            _native_vba_inventory, _write_reconstructed_package,
        )
        from .application_contract import assert_application_contract
        root_resolved = root.resolve(strict=True)
        if (not root_resolved.name.startswith("DIOMIL_SYNTHETIC_REPLAN_")
                or root_resolved.parent.name != "previews"
                or checkpoint.checkpoint_path.parent != root_resolved
                or checkpoint.prepared_snapshot.parent != root_resolved
                or live.parent != root_resolved):
            raise ParentReplacementReconciliationError("Fictional checkpoint reconstruction outside approved scope")
        for path in (checkpoint.checkpoint_path, saved):
            _require_fictional_marker(path)
            assert_application_contract(path)
        source_parts, witness_parts = verify_vba_only_resource_drift(checkpoint.checkpoint_path, saved)
        inventory = _native_vba_inventory(checkpoint.checkpoint_path)
        if not inventory or inventory != _native_vba_inventory(saved):
            raise ParentReplacementReconciliationError("Fictional native VBA inventory differs")
        witness, witness_digest = saved, digest
        saved = folder / "restored-reconstructed.xlsm"
        _write_reconstructed_package(source_parts, witness_parts, witness, saved)
        digest = file_sha256(saved)
        _require_fictional_marker(saved)
        assert_application_contract(saved)
        if (inventory != _native_vba_inventory(saved) or file_sha256(witness) != witness_digest
                or _read_journal(saved) != checkpoint.prior_rows
                or read_daily_replacement_fact_rows(saved, include_restored=True) != plan.after_rows):
            raise ParentReplacementReconciliationError("Reconstructed fictional history or VBA differs")
        new_parts, _ = _package_members(saved, require_vba=True)
        if binary != {n: v for n, v in new_parts.items() if n.casefold().endswith((".bin", ".vba"))}:
            raise ParentReplacementReconciliationError("Reconstructed original binary resources changed")
    earlier = replace(facts, replacements=plan.retained_assignments,
                      states=views.expectations.states,
                      expected_therapist_grid=views.expectations.therapist_grid,
                      pending_reconciliation_clocks=())
    later = build_daily_input_projection_preflight(
        saved, service_date=facts.service_date, baseline_date=facts.baseline_date,
        approved_shared_memberships=facts.approved_shared_memberships,
        **({"allow_empty_day": True} if facts.allow_empty_day else {}),
        **({"allow_reconciliation_pending": True} if facts.allow_reconciliation_pending else {}),
    )
    rebound = _bind_same_initial_facts(earlier, later)
    if rebound.source_workbook_sha256 != digest:
        raise ParentReplacementReconciliationError("Restored source facts digest changed")
    journal_version = verify_native_excel_readonly(saved, checkpoint.prior_rows, excel_factory=journal_excel_factory)
    readback = verify_daily_input_projection_preflight_native_readonly(
        saved, preflight=rebound, expected_master_daily_cells=views.master_after,
        source_excel_factory=source_excel_factory, input_ledger_excel_factory=input_ledger_excel_factory,
        master_excel_factory=master_excel_factory, therapist_excel_factory=therapist_excel_factory,
    )
    if (readback.preflight != rebound or readback.source_workbook_sha256 != digest
            or not journal_version or file_sha256(saved) != digest
            or file_sha256(live) != plan.snapshot_sha256 or bool(workbook.Saved)
            or Path(str(workbook.FullName)).resolve(strict=True) != live
            or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != checkpoint.prior_rows):
        raise ParentReplacementReconciliationError("Independent restored checkpoint evidence changed")
    _require_checkpoint(checkpoint)
    return VerifiedParentInitialCheckpoint(
        checkpoint.prepared_snapshot, checkpoint.snapshot_sha256, saved, digest,
        checkpoint.operation, checkpoint.prior_rows, readback,
    )
