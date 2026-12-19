"""Read-only diagnosis of the preserved fictional restored checkpoint.

No Excel Save, restoration, solver, reconstruction, or authorization. Report
exact changed package names, XML structural deltas (never business values),
native VBA identity, and independent expected restored business readback.
"""
from __future__ import annotations

import argparse
from dataclasses import replace
from pathlib import Path
import sys
import traceback
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools.build_fictional_open_day_application_native import TODAY, TOMORROW, PT, PATIENT
from tools.rehearse_fictional_refreshed_replacement_gate_native import COVER, require
from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_full_rollback_audit import _package_members, _read_journal
from rehab_excel.daily_input_journal import decode_operation_journal
from rehab_excel.daily_input_operation import DailyInputOperationPhase
from rehab_excel.daily_input_parent_initial_checkpoint import verify_parent_initial_checkpoint, _bind_same_initial_facts
from rehab_excel.daily_input_parent_replacement_reconciliation import (
    collect_replacement_reconciliation_issues, prepare_parent_replacement_restore,
)
from rehab_excel.daily_input_parent_restore_views import prepare_parent_restore_views
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight
from rehab_excel.daily_input_projection_preflight_native import verify_daily_input_projection_preflight_native_readonly
from rehab_excel.daily_input_switch_vba_reconstruction import (
    _require_fictional_marker, _protected, _binding_xml, _native_vba_inventory,
    verify_vba_only_resource_drift,
)
from rehab_excel.daily_replacement_facts import read_daily_replacement_fact_rows
from rehab_excel.package_probe import WorkbookPackageProbe


def local_name(qname):
    return qname.rsplit("}", 1)[-1]


def xml_deltas(a, b, *, max_details=24):
    """Describe differing XML structure without returning any attribute values."""
    left, right = ET.fromstring(a), ET.fromstring(b)
    count, details = 0, []
    def add(message):
        nonlocal count
        count += 1
        if len(details) < max_details:
            details.append(message)
    def walk(x, y, path):
        if x.tag != y.tag:
            add(path + " TAG_CHANGED")
            return
        names = sorted(k for k in set(x.attrib) | set(y.attrib)
                       if x.attrib.get(k) != y.attrib.get(k))
        if names:
            add(path + " ATTRIBUTES_CHANGED=" + ",".join(local_name(k) for k in names))
        if x.text != y.text:
            add(path + " TEXT_CHANGED")
        if x.tail != y.tail:
            add(path + " TAIL_CHANGED")
        if len(x) != len(y):
            add(path + " CHILD_COUNT_CHANGED")
        for i, (child_x, child_y) in enumerate(zip(x, y), 1):
            walk(child_x, child_y, path + "/" + local_name(child_x.tag) + "[" + str(i) + "]")
    walk(left, right, "/" + local_name(left.tag))
    return count, tuple(details)


def package_diagnosis(source, witness):
    old, _ = _package_members(source, require_vba=True)
    new, _ = _package_members(witness, require_vba=True)
    removed, added = sorted(set(old) - set(new)), sorted(set(new) - set(old))
    changed = sorted(k for k in set(old) & set(new) if old[k] != new[k])
    for name in removed:
        print("REMOVED_MEMBER=" + name)
    for name in added:
        print("ADDED_MEMBER=" + name)
    print("PACKAGE_MEMBERSHIP_EXACT=" + ("YES" if not removed and not added else "NO"))
    for name in changed:
        print("CHANGED_MEMBER=" + name + " PROTECTED=" + ("YES" if _protected(name) else "NO")
              + " BEFORE_BYTES=" + str(len(old[name])) + " AFTER_BYTES=" + str(len(new[name])))
        if _protected(name) or name.endswith(".rels") or name == "[Content_Types].xml":
            try:
                count, details = xml_deltas(old[name], new[name])
            except ET.ParseError:
                print("  XML_COMPARISON=NOT_AVAILABLE")
            else:
                print("  XML_STRUCTURAL_DELTA_COUNT=" + str(count))
                for detail in details:
                    print("  " + detail)
    print("PROTECTED_CHANGED_COUNT=" + str(sum(_protected(k) for k in changed)))
    a, b = WorkbookPackageProbe(source), WorkbookPackageProbe(witness)
    sheet_names_match = a.sheet_names == b.sheet_names
    sheet_parts_match = sheet_names_match and all(a.sheet_part(n) == b.sheet_part(n) for n in a.sheet_names)
    print("SHEET_PART_MAPPING_EXACT=" + ("YES" if sheet_parts_match else "NO"))
    if sheet_parts_match:
        bindings = all(_binding_xml(old[a.sheet_part(n)], workbook=False)
                       == _binding_xml(new[b.sheet_part(n)], workbook=False) for n in a.sheet_names)
        print("WORKSHEET_VBA_CONTROL_BINDINGS_EXACT=" + ("YES" if bindings else "NO"))
    book_bindings = _binding_xml(old["xl/workbook.xml"], workbook=True) == _binding_xml(new["xl/workbook.xml"], workbook=True)
    print("WORKBOOK_VBA_SHEET_BINDINGS_EXACT=" + ("YES" if book_bindings else "NO"))
    try:
        verify_vba_only_resource_drift(source, witness)
    except Exception as exc:
        print("EXISTING_RESOURCE_GATE=STOP")
        print("RESOURCE_GATE_REASON=" + str(exc))
    else:
        print("EXISTING_RESOURCE_GATE=GREEN")


def run(folder):
    previews = (ROOT / "Excel" / "previews").resolve()
    require(folder.is_dir() and not folder.is_symlink() and folder.resolve().parent == previews
        and folder.name.startswith("DIOMIL_SYNTHETIC_REPLAN_"), "isolated_stopped_replan_required")
    folder = folder.resolve()
    snapshot, source, live = (folder / name for name in
        ("fictional-prepared.xlsm", "fictional-initial-checkpoint.xlsm", "fictional-live.xlsm"))
    candidates = tuple(folder.glob("restored-checkpoint-*/restored-staged.xlsm"))
    require(len(candidates) == 1 and not candidates[0].parent.is_symlink(), "one_preserved_restore_witness_required")
    witness = candidates[0]
    paths = (snapshot, source, live, witness)
    for path in paths:
        require(path.is_file() and not path.is_symlink(), "missing_fictional_evidence")
        _require_fictional_marker(path)
    hashes = {p: file_sha256(p) for p in paths}
    require(hashes[snapshot] == hashes[source] == hashes[live]
        and not (witness.parent / "replacement-plan.tsv").exists()
        and not (witness.parent / "replacement-response.json").exists(), "unexpected_live_or_solver_evidence")
    print("STAGE=EXACT_PACKAGE_DELTA", flush=True)
    package_diagnosis(source, witness)
    print("STAGE=NATIVE_VBA_IDENTITY_READONLY", flush=True)
    try:
        a, b = _native_vba_inventory(source), _native_vba_inventory(witness)
        print("NATIVE_VBA_COMPONENT_COUNT=" + str(len(a)))
        print("NATIVE_VBA_SOURCE_AND_TYPES_EXACT=" + ("YES" if a and a == b else "NO"))
    except Exception:
        print("NATIVE_VBA_INVENTORY=UNAVAILABLE")
        traceback.print_exc()
    print("STAGE=EXPECTED_RESTORED_BUSINESS_READONLY", flush=True)
    try:
        journal = decode_operation_journal(_read_journal(snapshot))
        require(len(journal) == 1 and journal[0].phase == DailyInputOperationPhase.PREPARED
            and journal[0].service_date == TODAY.isoformat(), "fictional_prepared_state")
        checkpoint = verify_parent_initial_checkpoint(snapshot, source, operation=journal[0],
            expected_snapshot_sha256=hashes[snapshot], baseline_date=TODAY,
            allow_reconciliation_pending=True)
        facts = checkpoint.readback.preflight
        require(len(facts.patients) == 1 and facts.patients[0].patient_id == "DEMO-P1"
            and facts.patients[0].display_name == PATIENT
            and facts.settings.therapist_names == (PT, COVER), "fictional_seed_identity")
        issues = collect_replacement_reconciliation_issues(existing=facts.replacements,
            session_by_id={s.session_id:s for s in facts.sessions}, daily=facts.daily_input,
            base_entries=facts.effective_base_entries)
        require(len(issues) == 1 and issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",),
            "exact_fictional_conflict")
        plan = prepare_parent_replacement_restore(checkpoint, selected_ids=(issues[0].replacement_id,))
        views = prepare_parent_restore_views(checkpoint, plan=plan)
        require(len(plan.before_rows) == 2 and
            tuple(r for r in plan.before_rows if r.replacement_date == TOMORROW) ==
            tuple(r for r in plan.after_rows if r.replacement_date == TOMORROW), "other_date_history")
        require(_read_journal(witness) == checkpoint.prior_rows
            and read_daily_replacement_fact_rows(witness, include_restored=True) == plan.after_rows,
            "restored_witness_history_mismatch")
        earlier = replace(facts, replacements=plan.retained_assignments,
            states=views.expectations.states, expected_therapist_grid=views.expectations.therapist_grid,
            pending_reconciliation_clocks=())
        later = build_daily_input_projection_preflight(witness, service_date=TODAY,
            baseline_date=TODAY, approved_shared_memberships=facts.approved_shared_memberships,
            allow_empty_day=facts.allow_empty_day, allow_reconciliation_pending=facts.allow_reconciliation_pending)
        rebound = _bind_same_initial_facts(earlier, later)
        require(rebound.source_workbook_sha256 == hashes[witness], "restored_witness_digest")
        version = verify_native_excel_readonly(witness, checkpoint.prior_rows)
        result = verify_daily_input_projection_preflight_native_readonly(witness, preflight=rebound,
            expected_master_daily_cells=views.master_after)
        require(bool(version) and result.preflight == rebound and result.source_workbook_sha256 == hashes[witness],
            "restored_witness_native_binding")
        print("RESTORED_WITNESS_HISTORY_AND_OTHER_DAY=GREEN")
        print("RESTORED_WITNESS_MASTER_AND_THERAPIST_NATIVE=GREEN")
        print("RESTORED_BUSINESS_READBACK=GREEN")
    except Exception:
        print("RESTORED_BUSINESS_READBACK=SAFETY_STOP")
        traceback.print_exc()
    finally:
        require(all(file_sha256(p) == digest for p, digest in hashes.items()), "preserved_evidence_changed")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")
        print("FILES_MODIFIED=NO")
        print("EXCEL_SAVE_REPEATED=NO")
        print("MACROS_EXECUTED=NO")
        print("REPLACEMENT_SOLVER_INVOKED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--stopped-output", type=Path, required=True)
    parser.add_argument("--confirm-fictional-only", action="store_true", required=True)
    args = parser.parse_args()
    try:
        run(args.stopped_output)
    except Exception:
        traceback.print_exc()
        print("DIAGNOSTIC=SAFETY_STOP")
        return 2
    print("DIAGNOSTIC=COMPLETE")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
