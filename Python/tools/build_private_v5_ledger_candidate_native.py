"""Build a NEW private V5 candidate with only the approved ledger VBA module.

No in-place source modification, no Apply/Restore, no macro execution.
This is a technical candidate, not operational or privacy acceptance.
"""
from __future__ import annotations

import argparse
import hashlib
import os
from pathlib import Path
import shutil
import sys
import tempfile

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_change_ledger_in_place_vba import (
    MODULE_NAME, HEADERS, VBA_CODE,
)
from tools.inspect_patient_program_vba_readback import canonical_source
from rehab_excel.vba_source_equivalence import equivalent_vba_readback
from rehab_excel.trial_demo_native_seed import assert_clean_native_demo_shell

EXPECTED_V5_FILE_SHA = "dbe6faafc87548502afa58a0d095b419f7a209f3c1e69e75d66ed04921eef958"
EXPECTED_V5_LEDGER_SHA = "9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826"
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"


class SafetyStop(Exception):
    pass


def digest(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def source_digest(source: str) -> str:
    return hashlib.sha256(canonical_source(source).encode("utf-8")).hexdigest()


def validate_private_paths(source: Path, output: Path, private_root: Path) -> tuple[Path, Path]:
    root = private_root.resolve()
    src = source.resolve()
    dst = output.resolve()
    if (root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or source.is_symlink() or output.is_symlink()
            or not src.is_file() or src.suffix.casefold() != ".xlsm"
            or src.parent != root or dst.parent != root
            or dst.suffix.casefold() != ".xlsm"
            or dst.exists() or src == dst
            or REPO_ROOT in src.parents or REPO_ROOT in dst.parents):
        raise SafetyStop("private_source_or_destination_invalid")
    if digest(src) != EXPECTED_V5_FILE_SHA:
        raise SafetyStop("v5_file_sha_mismatch")
    return src, dst


def module_source(component) -> str:
    module = component.CodeModule
    count = int(module.CountOfLines)
    if count < 0 or count > 100000:
        raise SafetyStop("invalid_vba_line_count")
    return canonical_source(str(module.Lines(1, count))) if count else ""


def get_component(components, name: str):
    try:
        return components.Item(name)
    except Exception:
        raise SafetyStop("required_vba_module_not_found") from None


def require_ledger_and_ui_contract(workbook) -> tuple[object, dict[str, str]]:
    if bool(workbook.ReadOnly):
        raise SafetyStop("staged_copy_is_readonly")
    sheet = workbook.Worksheets("DAILY_CHANGE_LEDGER")
    headers = tuple(str(sheet.Cells(1, i).Value or "").strip() for i in range(1, len(HEADERS) + 1))
    if headers != HEADERS or int(sheet.Visible) != 2:
        raise SafetyStop("ledger_sheet_schema_or_visibility_mismatch")
    components = workbook.VBProject.VBComponents
    names = [str(components.Item(i).Name) for i in range(1, int(components.Count) + 1)]
    if names.count(MODULE_NAME) != 1 or names.count("modDailyInputAction") != 1:
        raise SafetyStop("required_vba_component_count_mismatch")
    previous = module_source(get_component(components, MODULE_NAME))
    if source_digest(previous) != EXPECTED_V5_LEDGER_SHA:
        raise SafetyStop("embedded_v5_ledger_sha_mismatch")
    daily = module_source(get_component(components, "modDailyInputAction"))
    required = (
        "ValidateDailyChangePayload parts",
        "PersistDailyChangePayload parts",
        "RefreshDailyChangeLedgerView",
    )
    if not all(token in daily for token in required):
        raise SafetyStop("daily_input_ledger_integration_not_present")
    # Never switch on operational Apply/Restore. Keep existing writer gate.
    if "DailyInputJournalApplyEnabled()" not in canonical_source(VBA_CODE):
        raise SafetyStop("approved_ledger_missing_journal_gate")
    untouched = {
        name: source_digest(module_source(get_component(components, name)))
        for name in names if name != MODULE_NAME
    }
    return get_component(components, MODULE_NAME), untouched


def mismatch_metadata(expected: str, actual: str) -> dict[str, object]:
    """Bounded, non-content diagnostics of COM VBA source normalization."""
    import unicodedata

    expected = canonical_source(expected)
    actual = canonical_source(actual)
    left, right = expected.splitlines(), actual.splitlines()
    changed = [
        index + 1 for index in range(min(len(left), len(right)))
        if left[index] != right[index]
    ]
    def folded(value: str) -> str:
        return "".join(value.split()).casefold()

    return {
        "expected_lines": len(left),
        "actual_lines": len(right),
        "changed_line_count": len(changed) + abs(len(left) - len(right)),
        "changed_line_indexes_first_12": ",".join(map(str, changed[:12])) or "NONE",
        "casefold_equal": expected.casefold() == actual.casefold(),
        "nfkc_equal": unicodedata.normalize("NFKC", expected) == unicodedata.normalize("NFKC", actual),
        "whitespace_and_case_equal": folded(expected) == folded(actual),
        "expected_question_marks": expected.count("?"),
        "actual_question_marks": actual.count("?"),
        "expected_nonascii": sum(ord(char) > 127 for char in expected),
        "actual_nonascii": sum(ord(char) > 127 for char in actual),
    }


def emit_mismatch_metadata(expected: str, actual: str) -> None:
    for label, value in mismatch_metadata(expected, actual).items():
        print(f"VBA_READBACK_{label.upper()}={value}")


def install_only_ledger_source(component) -> None:
    module = component.CodeModule
    old_lines = int(module.CountOfLines)
    if old_lines:
        module.DeleteLines(1, old_lines)
    module.AddFromString(VBA_CODE)
    actual = module_source(component)
    if not equivalent_vba_readback(VBA_CODE, actual):
        emit_mismatch_metadata(VBA_CODE, actual)
        raise SafetyStop("ledger_write_readback_mismatch")


def verify_others(workbook, original: dict[str, str]) -> None:
    components = workbook.VBProject.VBComponents
    names = [str(components.Item(i).Name) for i in range(1, int(components.Count) + 1)]
    if set(names) != set(original) | {MODULE_NAME} or len(names) != len(original) + 1:
        raise SafetyStop("other_vba_components_changed")
    for name, old_sha in original.items():
        if source_digest(module_source(get_component(components, name))) != old_sha:
            raise SafetyStop("other_vba_module_source_changed")
    if not equivalent_vba_readback(
        VBA_CODE, module_source(get_component(components, MODULE_NAME))
    ):
        raise SafetyStop("approved_ledger_readback_mismatch")


def build(source: Path, output: Path, private_root: Path) -> int:
    if sys.platform != "win32":
        raise SafetyStop("native_windows_excel_required")
    src, dst = validate_private_paths(source, output, private_root)
    # Strictly read-only preflight of the existing private V5, before a staged copy.
    try:
        assert_clean_native_demo_shell(src)
    except Exception:
        raise SafetyStop("v5_clean_demo_shell_preflight_failed") from None
    import win32com.client  # type: ignore[import-not-found]

    original_sha = digest(src)
    excel = workbook = reopen = None
    success = False
    published_by_this_run = False
    # Stage only inside the private directory, not inside the repository.
    with tempfile.TemporaryDirectory(prefix="DIOMIL_LEDGER_STAGE_", dir=private_root) as tmp:
        staged = Path(tmp) / "V5_LEDGER_STAGE.xlsm"
        shutil.copy2(src, staged)
        if digest(staged) != original_sha:
            raise SafetyStop("staged_source_hash_mismatch")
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
            component, untouched = require_ledger_and_ui_contract(workbook)
            install_only_ledger_source(component)
            verify_others(workbook, untouched)
            workbook.Save()
            workbook.Close(SaveChanges=False)
            workbook = None
            reopen = excel.Workbooks.Open(
                str(staged), UpdateLinks=0, ReadOnly=True,
                AddToMru=False, IgnoreReadOnlyRecommended=True,
            )
            if not bool(reopen.ReadOnly):
                raise SafetyStop("reopen_not_readonly")
            verify_others(reopen, untouched)
            reopen.Close(SaveChanges=False)
            reopen = None
            if digest(src) != original_sha or dst.exists():
                raise SafetyStop("original_changed_or_destination_occupied")
            # Exclusive create, never overwrite a private file.
            with dst.open("xb") as out:
                published_by_this_run = True
                with staged.open("rb") as inp:
                    shutil.copyfileobj(inp, out)
            if digest(dst) != digest(staged):
                raise SafetyStop("published_candidate_hash_mismatch")
            if digest(src) != original_sha:
                raise SafetyStop("source_changed_during_publishing")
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
            if not success and published_by_this_run and dst.exists():
                try: dst.unlink()
                except Exception: pass
    if digest(src) != original_sha:
        raise SafetyStop("source_sha_changed_after_build")
    print("V5_LEDGER_CANDIDATE=CREATED")
    print("V5_SOURCE_UNCHANGED=YES")
    print("ONLY_LEDGER_VBA_SOURCE_REPLACED=YES")
    print("OTHER_VBA_SOURCE_READBACK_UNCHANGED=YES")
    print("NATIVE_SAVE_REOPEN=PASS")
    print("MACROS_EXECUTED=NO")
    print("APPLY_RESTORE_INVOKED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    print("PRIVACY_ACCEPTANCE=NO")
    print("OUTPUT_SHA256=" + digest(dst))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--private-root", required=True, type=Path)
    args = parser.parse_args()
    try:
        return build(args.source, args.output, args.private_root)
    except Exception as exc:
        # Never reveal COM error strings, paths or patient data.
        code = exc.args[0] if isinstance(exc, SafetyStop) else type(exc).__name__
        print("V5_LEDGER_CANDIDATE=SAFETY_STOP")
        print("REASON_CODE=" + str(code))
        print("OPERATIONAL_ACCEPTANCE=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
