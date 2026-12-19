"""Resume the stopped fictional replan after repairing ONLY private-sheet protection.

Never edits prior evidence or the operational workbook. Obtain the actual
Excel protection element from a separate native witness, transplant only that
element into the preserved original package, prove every other member exact,
then reuse the original native checkpoint gates and connected solver.
"""
from __future__ import annotations
import argparse
from pathlib import Path
import re
from shutil import copyfile
import sys
import traceback
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from tools.rehearse_fictional_refreshed_replacement_gate_native import COVER, OLD_TIME, require, prepared
from tools.rehearse_fictional_restore_and_replan_native import finish
from tools.build_fictional_open_day_application_native import TODAY, TOMORROW, PT, OT, PATIENT
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_draft_archive import _area
from rehab_excel.daily_input_full_rollback_audit import _package_members, _read_journal
from rehab_excel.daily_input_journal import decode_operation_journal
from rehab_excel.daily_input_operation import DailyInputOperationPhase
from rehab_excel.daily_input_parent_initial_checkpoint import _bind_same_initial_facts
from rehab_excel.daily_input_projection_preflight import build_daily_input_projection_preflight, _provider_roster
from rehab_excel.daily_input_switch_candidate import _open_native
from rehab_excel.daily_input_switch_vba_reconstruction import _require_fictional_marker
from rehab_excel.daily_replacement_facts import SHEET_NAME as FACTS, read_daily_replacement_fact_rows
from rehab_excel.master_daily_projection import build_master_daily_cells
from rehab_excel.package_probe import WorkbookPackageProbe

LEDGER = "DAILY_CHANGE_LEDGER"
PRIVATE = (LEDGER, FACTS)
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
PROTECTION = re.compile(rb"<sheetProtection(?:\s[^<>]*)?/>")


def protection_only_xml(original: bytes, witness: bytes) -> bytes:
    """Copy one Excel-generated self-closing element, not all witness XML."""
    a, b = ET.fromstring(original), ET.fromstring(witness)
    require(a.tag == b.tag == NS + "worksheet", "worksheet_namespace")
    old_nodes = a.findall(NS + "sheetProtection")
    new_nodes = b.findall(NS + "sheetProtection")
    require(len(old_nodes) <= 1 and len(new_nodes) == 1, "protection_element_count")
    require(not old_nodes or old_nodes[0].get("sheet") not in ("1", "true"), "already_protected")
    require(new_nodes[0].get("sheet") in ("1", "true")
        and new_nodes[0].get("objects") in ("1", "true")
        and new_nodes[0].get("scenarios") in ("1", "true"), "native_protection_flags")
    require(not any(k in new_nodes[0].attrib for k in ("password", "hashValue", "saltValue", "algorithmName")),
        "unexpected_protection_password")
    old_match = tuple(PROTECTION.finditer(original))
    new_match = tuple(PROTECTION.finditer(witness))
    require(len(old_match) == len(old_nodes) and len(new_match) == 1, "unsupported_protection_serialization")
    element = new_match[0].group()
    if old_match:
        i, j = old_match[0].span()
        result = original[:i] + element + original[j:]
    else:
        # Sheet protection follows sheetData (and optional sheetCalcPr).
        # The canonical private ledger/facts have literal rows, no sheetCalcPr.
        require(a.find(NS + "sheetCalcPr") is None
            and original.count(b"</sheetData>") == 1, "unsupported_protection_insertion")
        i = original.index(b"</sheetData>") + len(b"</sheetData>")
        result = original[:i] + element + original[i:]
    parsed = ET.fromstring(result)
    actual = parsed.findall(NS + "sheetProtection")
    require(len(actual) == 1 and actual[0].attrib == new_nodes[0].attrib, "protection_element_mismatch")
    for node in old_nodes:
        a.remove(node)
    parsed.remove(actual[0])
    require(ET.tostring(a) == ET.tostring(parsed), "nonprotection_XML_changed")
    return result


def repair_snapshot(original, witness, corrected):
    # Carry every original package member, even VBA, controls and workbook
    # relationships, byte-for-byte; only protection of the two named sheets
    # can be changed. Do not copy native witness business cells.
    original_hash = file_sha256(original)
    _require_fictional_marker(original)
    wb = load_workbook(original, read_only=False, data_only=False, keep_vba=False)
    try:
        require(all(wb[name].sheet_state == "veryHidden" for name in PRIVATE), "private_sheet_visibility_changed")
        missing = tuple(name for name in PRIVATE if not wb[name].protection.sheet)
    finally:
        wb.close()
    require(LEDGER in missing, "expected_missing_ledger_protection")
    print("MISSING_PRIVATE_PROTECTION=" + ",".join(missing), flush=True)
    copyfile(original, witness)
    def stage(book):
        for name in PRIVATE:
            ws = book.Worksheets(name)
            require(int(ws.Visible) == 2 and bool(ws.ProtectContents) == (name not in missing),
                "native_private_sheet_state_mismatch")
            if name in missing:
                ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
            require(bool(ws.ProtectContents), "native_protect_failed")
        book.Save()
        require(bool(book.Saved), "native_protection_witness_save")
    _open_native(witness, read_only=False, action=stage)
    witness_hash = file_sha256(witness)
    def verify_native(book):
        for name in PRIVATE:
            ws = book.Worksheets(name)
            require(int(ws.Visible) == 2 and bool(ws.ProtectContents), "native_private_sheet_readback")
    _open_native(witness, read_only=True, action=verify_native)
    old_parts, _ = _package_members(original, require_vba=True)
    native_parts, _ = _package_members(witness, require_vba=True)
    a, b = WorkbookPackageProbe(original), WorkbookPackageProbe(witness)
    changed = {}
    for name in missing:
        target = a.sheet_part(name)
        require(target == b.sheet_part(name) and target not in changed, "private_sheet_mapping_drift")
        changed[target] = protection_only_xml(old_parts[target], native_parts[target])
    with ZipFile(original) as src, corrected.open("xb") as stream:
        with ZipFile(stream, "w") as out:
            out.comment = src.comment
            for info in src.infolist():
                out.writestr(info, changed.get(info.filename, old_parts[info.filename]))
    actual, _ = _package_members(corrected, require_vba=True)
    require(actual == dict(old_parts, **changed), "corrected_package_not_exact")
    require({k for k in old_parts if old_parts[k] != actual[k]} == set(changed),
        "unexpected_member_difference")
    digest = file_sha256(corrected)
    _require_fictional_marker(corrected)
    _open_native(corrected, read_only=True, action=verify_native)
    assert_application_contract(corrected)
    require(file_sha256(original) == original_hash and file_sha256(witness) == witness_hash
        and file_sha256(corrected) == digest, "protection_evidence_changed")
    print("PRIVATE_SHEETS_NATIVE_PROTECTION=GREEN")
    print("ALL_OTHER_PACKAGE_MEMBERS_EXACT=GREEN")
    return corrected



def reuse_protected_snapshot(original, protected, output, hashes):
    """Reuse the previous exact protected package; no Excel Save whatsoever."""
    witness = protected / "fictional-protection-native-witness.xlsm"
    corrected = protected / "fictional-prepared.xlsm"
    initial = protected / "fictional-initial-checkpoint.xlsm"
    live = protected / "fictional-live.xlsm"
    for path in (witness, corrected, initial, live):
        require(path.is_file() and not path.is_symlink(), "missing_protected_evidence")
        _require_fictional_marker(path)
        hashes[path] = file_sha256(path)
    require(hashes[corrected] == hashes[initial] == hashes[live]
        and not (protected / "stale-plan.tsv").exists()
        and not list(protected.glob("restored-checkpoint-*")), "not_protected_initial_checkpoint_stop")
    wb = load_workbook(original, read_only=False, data_only=False, keep_vba=False)
    try:
        require(all(wb[name].sheet_state == "veryHidden" for name in PRIVATE), "original_private_visibility")
        missing = tuple(name for name in PRIVATE if not wb[name].protection.sheet)
        expected_rows = tuple((row, wb[LEDGER].cell(row, 9).value)
                              for row in range(2, wb[LEDGER].max_row + 1)
                              if wb[LEDGER].cell(row, 1).value is not None)
    finally:
        wb.close()
    require(LEDGER in missing and len(expected_rows) == 2
        and all(type(value) is int and 7 <= value <= 1048576 for _, value in expected_rows),
        "original_fictional_row_identities")
    old_parts, _ = _package_members(original, require_vba=True)
    witness_parts, _ = _package_members(witness, require_vba=True)
    actual, _ = _package_members(corrected, require_vba=True)
    a, b = WorkbookPackageProbe(original), WorkbookPackageProbe(witness)
    changes = {}
    for name in missing:
        target = a.sheet_part(name)
        require(target == b.sheet_part(name) and target not in changes, "private_sheet_mapping_drift")
        changes[target] = protection_only_xml(old_parts[target], witness_parts[target])
    require(actual == dict(old_parts, **changes), "previous_protected_package_not_exact")
    require({k for k in old_parts if old_parts[k] != actual[k]} == set(changes),
        "previous_protected_member_difference")
    # Prove the precise native type discrepancy on the actual protected
    # fixture before invoking the unchanged canonical identity comparison.
    def native_check(book):
        for name in PRIVATE:
            ws = book.Worksheets(name)
            require(int(ws.Visible) == 2 and bool(ws.ProtectContents), "protected_native_state")
        ledger = book.Worksheets(LEDGER)
        doubles = 0
        for row, expected in expected_rows:
            cell = ledger.Cells(row, 9)
            value = cell.Value2
            require(not bool(cell.HasFormula) and type(value) in (int, float)
                and value == expected, "native_source_row_identity_mismatch")
            doubles += int(type(value) is float)
        return doubles
    doubles = _open_native(corrected, read_only=True, action=native_check)
    require(file_sha256(corrected) == hashes[corrected], "protected_snapshot_changed")
    snapshot = output / "fictional-prepared.xlsm"
    copyfile(corrected, snapshot)
    require(file_sha256(snapshot) == hashes[corrected], "protected_snapshot_copy_changed")
    print("PROTECTED_CHECKPOINT_REUSED_BYTE_EXACT=GREEN")
    print("NATIVE_SOURCE_ROW_DOUBLE_COUNT=" + str(doubles))
    print("NO_PROTECTION_SAVE_REPEATED=YES", flush=True)
    return snapshot

def run(source, prior, output, *, protected_output=None):
    previews = (ROOT / "Excel" / "previews").resolve()
    require(source.is_file() and not source.is_symlink() and source.resolve().parent.parent == previews
        and source.parent.name.startswith("DIOMIL_SYNTHETIC_REFRESH_")
        and source.name == "fictional-covers-intraday-refresh.xlsm", "accepted_intraday_fixture_required")
    require(prior.is_dir() and not prior.is_symlink() and prior.resolve().parent == previews
        and prior.name.startswith("DIOMIL_SYNTHETIC_REPLAN_"), "previous_fictional_stop_required")
    require(output.parent.resolve() == previews and not output.exists()
        and output.name.startswith("DIOMIL_SYNTHETIC_REPLAN_"), "fresh_evidence_required")
    if protected_output is not None:
        require(protected_output.is_dir() and not protected_output.is_symlink()
            and protected_output.resolve().parent == previews
            and protected_output.name.startswith("DIOMIL_SYNTHETIC_REPLAN_")
            and protected_output.resolve() != prior.resolve(), "previous_protected_stop_required")
        protected_output = protected_output.resolve()
    source, prior = source.resolve(), prior.resolve()
    layout = prior / "fictional-layout-and-form.xlsm"
    original = prior / "fictional-prepared.xlsm"
    stopped = prior / "fictional-initial-checkpoint.xlsm"
    old_live = prior / "fictional-live.xlsm"
    evidence = (source, layout, original, stopped, old_live)
    for path in evidence:
        require(path.is_file() and not path.is_symlink(), "missing_preserved_file")
        _require_fictional_marker(path)
    hashes = {path: file_sha256(path) for path in evidence}
    require(hashes[original] == hashes[stopped] == hashes[old_live]
        and not (prior / "stale-plan.tsv").exists()
        and not list(prior.glob("restored-checkpoint-*")), "not_initial_checkpoint_stop")
    journal = decode_operation_journal(_read_journal(original))
    require(len(journal) == 1 and journal[0].phase == DailyInputOperationPhase.PREPARED
        and journal[0].source_sha256 == hashes[layout] and journal[0].service_date == TODAY.isoformat(),
        "preserved_prepared_binding")
    operation = journal[0]
    initial = prepared(source)
    require(not _read_journal(source)
        and len(initial.context.patients) == 1
        and initial.context.patients[0].patient_id == "DEMO-P1"
        and initial.context.patients[0].display_name == PATIENT
        and initial.context.therapist_names == (PT, COVER), "fictional_identity")
    issues = initial.outgoing_reconciliation_issues
    require(len(issues) == 1 and issues[0].reasons == ("CROSS_SPECIALTY_CONFLICT",)
        and not initial.incoming_reconciliation_issues
        and initial.context.outgoing.replacements[0].replacement_time == OLD_TIME, "accepted_refresh_conflict")
    prior_history = read_daily_replacement_fact_rows(source)
    require(len(prior_history) == 2 and all(r.is_active for r in prior_history)
        and read_daily_replacement_fact_rows(original) == prior_history, "preserved_two_cover_history")
    facts = build_daily_input_projection_preflight(original, service_date=TODAY,
        baseline_date=TODAY, allow_reconciliation_pending=True)
    require(len(facts.pending_reconciliation_clocks) == 1
        and len(facts.replacements) == 1 and facts.replacements[0].replacement_id == issues[0].replacement_id,
        "exact_provisional_conflict")
    wb = load_workbook(original, read_only=False, data_only=False, keep_vba=False)
    try:
        area = _area(wb["DAILY_INPUT"], "PY_THERAPISTS")
    finally:
        wb.close()
    _, labels = _provider_roster(facts.settings, facts.students)
    dated = build_master_daily_cells(original, service_date=TODAY, projection=facts.expected_projection,
        entries=facts.effective_base_entries, states=facts.states, patients=facts.patients,
        provider_labels=labels, stable_entries=facts.stable_base_entries)
    ot_cell = next(cell for cell in dated if cell.column == 8)
    require(ot_cell.effective_recurring and ot_cell.literal.splitlines()[0] == "10:00"
        and ot_cell.literal.splitlines()[-1] == OT and not ot_cell.strike, "effective_master_OT")

    output.mkdir()
    if protected_output is None:
        print("STAGE=RESUME_PROTECTION_ONLY_FROM_PRESERVED_CHECKPOINT", flush=True)
        snapshot = repair_snapshot(original, output / "fictional-protection-native-witness.xlsm",
            output / "fictional-prepared.xlsm")
    else:
        print("STAGE=REUSE_PROTECTED_CHECKPOINT_WITH_NATIVE_ROW_READBACK", flush=True)
        snapshot = reuse_protected_snapshot(original, protected_output, output, hashes)
    corrected_facts = build_daily_input_projection_preflight(snapshot, service_date=TODAY,
        baseline_date=TODAY, allow_reconciliation_pending=True)
    _bind_same_initial_facts(facts, corrected_facts)
    require(_read_journal(snapshot) == _read_journal(original)
        and read_daily_replacement_fact_rows(snapshot) == prior_history, "history_changed")
    print("ORIGINAL_PREPARED_FACTS_UNCHANGED=GREEN")
    print("NO_SEED_OR_CANONICAL_INSTALL_REPEATED=YES", flush=True)
    try:
        finish(source, output, snapshot, output / "fictional-initial-checkpoint.xlsm",
            output / "fictional-live.xlsm", operation, hashes[source],
            issues, prior_history, area, ot_cell)
    finally:
        require(all(file_sha256(path) == digest for path, digest in hashes.items()),
            "prior_evidence_changed")
        print("PRIOR_STOP_EVIDENCE_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--intraday-fixture", type=Path, required=True)
    parser.add_argument("--previous-output", type=Path, required=True)
    parser.add_argument("--protected-output", type=Path,
        help="Already protected stopped evidence; resume without another Excel Save")
    parser.add_argument("--confirm-fictional-only", action="store_true", required=True)
    args = parser.parse_args()
    output = ROOT / "Excel" / "previews" / ("DIOMIL_SYNTHETIC_REPLAN_" + uuid4().hex[:12])
    try:
        run(args.intraday_fixture, args.previous_output, output,
            protected_output=args.protected_output)
    except Exception:
        print("FICTIONAL_RESTORE_AND_REPLAN=SAFETY_STOP")
        traceback.print_exc()
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("OUTPUT_DIR=" + str(output))
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("NEW_REPLACEMENT_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
