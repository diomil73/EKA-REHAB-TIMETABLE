"""Produce a NEW private candidate with the approved disabled journal bridge.

Input: the hash-pinned V5 ledger candidate.  Two disposable stages:
1) provision/verify protected journal sheet through the existing native probe;
2) install only the approved modDailyInputJournal and verify VBA/headers/reopen.
Never invoke Apply, Restore, journal probes, or operational writes.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import shutil
import sys
import tempfile

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.application_contract import assert_application_contract
from rehab_excel.daily_input_journal import JOURNAL_HEADERS, JOURNAL_SHEET
from rehab_excel.daily_input_journal_vba import (
    JOURNAL_MODULE_NAME, JOURNAL_MODULE_CODE,
)
from rehab_excel.daily_input_journal_sheet import read_native_journal_rows
from rehab_excel.trial_demo_native_seed import assert_clean_native_demo_shell
from rehab_excel.vba_source_equivalence import equivalent_vba_readback
from tools.provision_daily_input_journal_native import (
    NativeJournalProvisionError, provision_daily_input_journal,
)

EXPECTED_INPUT_SHA = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"


class CandidateSafetyStop(Exception):
    pass


def digest(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def validate_paths(source: Path, destination: Path, private_root: Path) -> tuple[Path, Path, Path]:
    root = private_root.resolve()
    src = source.resolve()
    dst = destination.resolve()
    if (root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or source.is_symlink() or destination.is_symlink()
            or not src.is_file() or src.suffix.casefold() != ".xlsm"
            or dst.suffix.casefold() != ".xlsm"
            or src.parent != root or dst.parent != root
            or dst.exists() or src == dst
            or REPO_ROOT in src.parents or REPO_ROOT in dst.parents):
        raise CandidateSafetyStop("private_source_or_destination_invalid")
    if digest(src) != EXPECTED_INPUT_SHA:
        raise CandidateSafetyStop("ledger_candidate_input_hash_mismatch")
    return src, dst, root


def snapshot_modules(workbook) -> dict[str, str]:
    components = workbook.VBProject.VBComponents
    entries = {}
    for index in range(1, int(components.Count) + 1):
        component = components.Item(index)
        name = str(component.Name)
        if name in entries:
            raise CandidateSafetyStop("duplicate_vba_component")
        code = component.CodeModule
        count = int(code.CountOfLines)
        if count < 0 or count > 100000:
            raise CandidateSafetyStop("invalid_vba_source_line_count")
        text = str(code.Lines(1, count)) if count else ""
        entries[name] = text
    return entries


def verify_existing_modules(baseline: dict[str, str], observed: dict[str, str]) -> None:
    if set(observed) != set(baseline) | {JOURNAL_MODULE_NAME}:
        raise CandidateSafetyStop("unexpected_vba_component_set")
    for name, old in baseline.items():
        if not equivalent_vba_readback(old, observed[name]):
            raise CandidateSafetyStop("preexisting_vba_source_changed")
    if not equivalent_vba_readback(JOURNAL_MODULE_CODE, observed[JOURNAL_MODULE_NAME]):
        raise CandidateSafetyStop("journal_module_source_identity_mismatch")


def sheet_manifest(workbook) -> tuple[tuple[str, int, bool], ...]:
    return tuple(
        (
            str(workbook.Worksheets(i).Name),
            int(workbook.Worksheets(i).Visible),
            bool(workbook.Worksheets(i).ProtectContents),
        )
        for i in range(1, int(workbook.Worksheets.Count) + 1)
    )


def verify_journal_sheet(workbook) -> None:
    journal = workbook.Worksheets(JOURNAL_SHEET)
    if int(journal.Visible) != 2 or not bool(journal.ProtectContents):
        raise CandidateSafetyStop("journal_sheet_visibility_or_protection_failed")
    headers = tuple(journal.Cells(1, i).Value2 for i in range(1, len(JOURNAL_HEADERS) + 1))
    if headers != JOURNAL_HEADERS:
        raise CandidateSafetyStop("journal_sheet_header_mismatch")
    if read_native_journal_rows(journal):
        raise CandidateSafetyStop("journal_not_empty")


def build(source: Path, destination: Path, private_root: Path) -> int:
    if sys.platform != "win32":
        raise CandidateSafetyStop("windows_excel_required")
    src, dst, root = validate_paths(source, destination, private_root)
    if "DailyInputJournalApplyEnabled = False" not in JOURNAL_MODULE_CODE:
        raise CandidateSafetyStop("journal_gate_not_disabled")
    if not equivalent_vba_readback(JOURNAL_MODULE_CODE, JOURNAL_MODULE_CODE):
        raise CandidateSafetyStop("journal_source_contract_invalid")
    # Read-only structural check before native modification of *any* staged copy.
    assert_clean_native_demo_shell(src)
    original_hash = digest(src)
    import win32com.client  # type: ignore[import-not-found]

    excel = workbook = reopen = None
    published = False
    success = False
    with tempfile.TemporaryDirectory(prefix="DIOMIL_JOURNAL_STAGE_", dir=root) as tempdir:
        staged = Path(tempdir) / "V5_JOURNAL_NATIVE_STAGE.xlsm"
        provision = provision_daily_input_journal(src, staged)
        if not provision.get("native_save_reopen_verified") or not provision.get("vba_preserved"):
            raise CandidateSafetyStop("journal_sheet_native_provision_not_verified")
        if digest(src) != original_hash:
            raise CandidateSafetyStop("original_changed_during_journal_provision")
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False
            excel.ScreenUpdating = False
            excel.AutomationSecurity = 3
            workbook = excel.Workbooks.Open(
                str(staged), UpdateLinks=0, ReadOnly=False,
                AddToMru=False, IgnoreReadOnlyRecommended=True,
            )
            if bool(workbook.ReadOnly) or bool(workbook.VBASigned):
                raise CandidateSafetyStop("stage_readonly_or_signed")
            verify_journal_sheet(workbook)
            before_sheets = sheet_manifest(workbook)
            before_modules = snapshot_modules(workbook)
            if JOURNAL_MODULE_NAME in before_modules:
                raise CandidateSafetyStop("journal_bridge_already_present")
            # Write one approved standard module in an isolated candidate.
            module = workbook.VBProject.VBComponents.Add(1)
            module.Name = JOURNAL_MODULE_NAME
            module.CodeModule.AddFromString(JOURNAL_MODULE_CODE)
            verify_existing_modules(before_modules, snapshot_modules(workbook))
            if sheet_manifest(workbook) != before_sheets:
                raise CandidateSafetyStop("worksheet_manifest_changed_by_module")
            workbook.Save()
            workbook.Close(SaveChanges=False)
            workbook = None
            reopen = excel.Workbooks.Open(
                str(staged), UpdateLinks=0, ReadOnly=True,
                AddToMru=False, IgnoreReadOnlyRecommended=True,
            )
            if not bool(reopen.ReadOnly):
                raise CandidateSafetyStop("verification_reopen_not_readonly")
            verify_journal_sheet(reopen)
            verify_existing_modules(before_modules, snapshot_modules(reopen))
            if sheet_manifest(reopen) != before_sheets:
                raise CandidateSafetyStop("worksheet_manifest_changed_after_save")
            reopen.Close(SaveChanges=False)
            reopen = None
            # The existing application contract must pass BEFORE publication.
            assert_clean_native_demo_shell(staged)
            assert_application_contract(staged)
            if digest(src) != original_hash or dst.exists():
                raise CandidateSafetyStop("original_changed_or_destination_occupied")
            with dst.open("xb") as target:
                published = True
                with staged.open("rb") as existing:
                    shutil.copyfileobj(existing, target)
            if digest(dst) != digest(staged):
                raise CandidateSafetyStop("published_candidate_hash_mismatch")
            success = True
        finally:
            if reopen is not None:
                try: reopen.Close(SaveChanges=False)
                except Exception: pass
            if workbook is not None:
                try: workbook.Close(SaveChanges=False)
                except Exception: pass
            if excel is not None:
                try: excel.Quit()
                except Exception: pass
            if not success and published and dst.exists():
                try: dst.unlink()
                except Exception: pass

    if digest(src) != original_hash:
        raise CandidateSafetyStop("original_hash_changed_after_build")
    print("V5_JOURNAL_COMPLETED_CANDIDATE=CREATED")
    print("SOURCE_HASH_UNCHANGED=YES")
    print("JOURNAL_SHEET_PROTECTED_VERYHIDDEN=YES")
    print("JOURNAL_MODULE_INSTALLED_APPROVED=YES")
    print("OTHER_MODULE_SOURCES_PRESERVED=YES")
    print("APPLICATION_CONTRACT=GREEN")
    print("NATIVE_SAVE_REOPEN=PASS")
    print("MACROS_EXECUTED=NO")
    print("APPLY_RESTORE_INVOKED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    print("PRIVACY_ACCEPTANCE=NO")
    print("OUTPUT_SHA256=" + digest(dst))
    return 0


# Explicit allowlist of in-repository native provisioner stages. Never show the
# exception's embedded COM message, path, source code, workbook cell or patient.
PROVISION_STAGES = (
    "create isolated copy",
    "verify source unchanged after copy",
    "start isolated Excel instance",
    "configure isolated Excel instance",
    "open disposable workbook for provisioning",
    "verify unsigned source VBA project",
    "inspect original worksheet roster",
    "audit baseline VBA component exports",
    "audit original embedded UserForm OLE streams",
    "audit baseline UserForm designer properties",
    "create or validate protected journal sheet",
    "save disposable workbook in native Excel",
    "close provisioned workbook",
    "inspect VBA binary hash after native save",
    "reopen disposable workbook read-only",
    "verify native journal and original worksheet readback",
    "audit saved VBA modules and resources",
    "verify saved UserForm designer control semantics",
    "verify saved embedded UserForm OLE streams",
    "compare VBA modules after independent form resource verification",
    "close verification workbook and Excel",
    "verify final source and VBA hashes",
)
SAFE_CAUSE_CLASSES = frozenset({
    "NativeJournalProvisionError", "VbaSemanticAuditError",
    "VbaFormStorageError", "VbaFormDesignerAuditError",
    "DailyInputJournalSheetError", "com_error", "RuntimeError",
    "ValueError", "TypeError", "AttributeError", "PermissionError",
    "FileNotFoundError", "OSError", "KeyError",
})


def classify_native_provision_failure(error: NativeJournalProvisionError) -> tuple[str, str]:
    """Reveal only an approved static stage code and exception class."""
    import re

    message = str(error)
    match = re.match(r"^Stage=([^;\r\n]+); cause=([A-Za-z_][A-Za-z_0-9]*); detail=", message)
    if match is None:
        return "UNKNOWN_STAGE", "UNCLASSIFIED"
    stage, cause = match.groups()
    safe_stage = stage.upper().replace(" ", "_") if stage in PROVISION_STAGES else "UNKNOWN_STAGE"
    safe_cause = cause if cause in SAFE_CAUSE_CLASSES else "UNCLASSIFIED"
    return safe_stage, safe_cause


def classify_form_storage_failure(error: NativeJournalProvisionError) -> dict[str, int] | None:
    """Extract ONLY numerical OLE change totals from our trusted audit format.

    This does not classify differences as harmless, and never exposes user
    form names, stream names, actual data or exception details.
    """
    import re

    stage, cause = classify_native_provision_failure(error)
    if stage != "VERIFY_SAVED_EMBEDDED_USERFORM_OLE_STREAMS" or cause != "VbaFormStorageError":
        return None
    tail = str(error).partition("; detail=")[2]
    regex = (
        r"^Embedded UserForm storage stream mismatch: "
        r"forms_missing=(\\d+) forms_added=(\\d+) "
        r"streams_missing=(\\d+) streams_added=(\\d+) "
        r"streams_changed=(\\d+) forms_with_changed_streams=(\\d+)$"
    )
    match = re.fullmatch(regex, tail)
    if not match:
        return None
    keys = (
        "forms_missing", "forms_added", "streams_missing",
        "streams_added", "streams_changed", "forms_with_changed_streams",
    )
    result = dict(zip(keys, map(int, match.groups())))
    if any(value > 100000 for value in result.values()):
        return None
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        return build(args.source, args.output, args.private_root)
    except Exception as exc:
        # Redact any COM/private diagnostic text.
        reason = exc.args[0] if isinstance(exc, CandidateSafetyStop) else type(exc).__name__
        print("V5_JOURNAL_COMPLETED_CANDIDATE=SAFETY_STOP")
        print("REASON_CODE=" + str(reason))
        if isinstance(exc, NativeJournalProvisionError):
            stage, cause = classify_native_provision_failure(exc)
            print("PROVISION_FAILURE_STAGE=" + stage)
            print("PROVISION_FAILURE_CAUSE_CLASS=" + cause)
            counts = classify_form_storage_failure(exc)
            if counts is not None:
                for name, count in counts.items():
                    print("OLE_" + name.upper() + "=" + str(count))
        print("OPERATIONAL_ACCEPTANCE=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
