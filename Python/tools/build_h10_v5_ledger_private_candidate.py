"""Build a NEW private demo-shell candidate with ONLY the modern ledger VBA updated.

Never mutate the V5 source, any real-data workbook, or an existing output.
Macro execution is force-disabled; operational Restore/Apply stays closed.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import shutil
import sys

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from rehab_excel.daily_change_ledger_in_place_vba import (
    HEADERS,
    MODULE_NAME,
    VBA_CODE,
)
from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba
from rehab_excel.trial_demo_native_seed import assert_clean_native_demo_shell
from tools.diagnose_h10_v5_daily_input_ledger_patch_readonly import (
    DAILY_INPUT_MODULE,
    _installer_marker_literals,
    classify_installer_markers,
)
from tools.inspect_patient_program_vba_readback import canonical_source
from tools.diagnose_h10_v5_ledger_module_readonly import _module_literal_audit

V5_BASENAME = "DIOMIL_H10_CLEAN_SHELL_V5.xlsm"
ORIGINAL_LEDGER_SHA256 = "9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826"


def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _vba_sha256(source: str) -> str:
    return hashlib.sha256(canonical_source(source).encode("utf-8")).hexdigest()



def _persisted_ledger_matches(expected: str, actual: str) -> bool:
    """Accept Excel's VBA identifier recasing, never changed string literals.

    The native VBA editor may rewrite identifier capitalization when a module
    is imported. Same ordered lines, case-insensitive text, and exact quoted
    literals are all required. Any non-case-only change fails closed.
    """
    expected_lines = canonical_source(expected).splitlines()
    actual_lines = canonical_source(actual).splitlines()
    if len(expected_lines) != len(actual_lines):
        return False
    if any(left.casefold() != right.casefold()
           for left, right in zip(expected_lines, actual_lines)):
        return False
    _, changed_literal_lines, literals_exact = _module_literal_audit(
        expected, actual
    )
    return changed_literal_lines == 0 and literals_exact


def _component_source(component) -> str:
    module = component.CodeModule
    lines = int(module.CountOfLines)
    return str(module.Lines(1, lines)) if lines else ""


def _snapshot_components(workbook) -> dict[str, tuple[int, str]]:
    components = workbook.VBProject.VBComponents
    result = {}
    for index in range(1, int(components.Count) + 1):
        component = components.Item(index)
        name = str(component.Name)
        if name in result:
            raise RuntimeError("Duplicate VBA component name")
        result[name] = (int(component.Type), _vba_sha256(_component_source(component)))
    return result


def _validate_prepatched_daily_input(source: str) -> None:
    states = classify_installer_markers(source)
    if set(states) != {
        "PREFLIGHT", "APPLY", "ROLLBACK_FILTER", "ROLLBACK_RECOVERY", "REFRESH"
    } or any(state != "PATCHED" for state in states.values()):
        raise RuntimeError("DAILY_INPUT patch state is not exclusively PATCHED")
    markers = _installer_marker_literals()
    normalized = source.replace("\r\n", "\n").replace("\r", "\n")
    for key in (
        "new_preflight", "new_apply", "rollback_replacement",
        "error_replacement",
    ):
        if normalized.count(markers[key]) != 1:
            raise RuntimeError("DAILY_INPUT patched marker is duplicated or missing")
    if sum(
        normalized.count(markers[key])
        for key in ("normalized_refresh_replacement", "base_refresh_replacement")
    ) != 1:
        raise RuntimeError("DAILY_INPUT refresh marker is ambiguous")


def _check_private_paths(source_input: Path, output_input: Path) -> tuple[Path, Path]:
    source = source_input.resolve()
    output = output_input.resolve()
    if (
        source_input.is_symlink() or output_input.is_symlink()
        or not source.is_file() or source.name != V5_BASENAME
        or source.suffix.casefold() != ".xlsm"
        or output.suffix.casefold() != ".xlsm"
        or output.name == V5_BASENAME
        or output.exists()
        or source == output
        or source.parent != output.parent
        or ROOT in source.parents or ROOT in output.parents
        or source.parent.name != "DIOMIL_PRIVATE"
    ):
        raise RuntimeError("Private V5 source and fresh sibling XLSM output required")
    return source, output


def _assert_headers(workbook) -> None:
    ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
    if int(ledger.Visible) != 2:
        raise RuntimeError("Ledger is not VeryHidden")
    if any(
        bool(ledger.Cells(1, index).HasFormula)
        or ledger.Cells(1, index).Value2 != expected
        for index, expected in enumerate(HEADERS, start=1)
    ):
        raise RuntimeError("Modern A:L ledger headers mismatch")
    if ledger.Cells(1, len(HEADERS) + 1).Value2 not in (None, ""):
        raise RuntimeError("Unexpected ledger column after modern A:L")


def build_candidate(source_input: Path, output_input: Path, expected_source_sha256: str) -> int:
    if sys.platform != "win32":
        print("SAFETY STOP: Windows native Excel required")
        return 2
    if len(expected_source_sha256) != 64 or any(
        c not in "0123456789abcdef" for c in expected_source_sha256.lower()
    ):
        print("SAFETY STOP: explicit source SHA256 required")
        return 2
    try:
        source, output = _check_private_paths(source_input, output_input)
    except Exception:
        print("SAFETY STOP: invalid private source/output paths")
        return 2

    if _file_sha256(source) != expected_source_sha256.lower():
        print("SAFETY STOP: source SHA256 mismatch")
        return 2
    try:
        # The existing private shell must be free of patient and operational
        # records even though this operation only updates a VBA module.
        assert_clean_native_demo_shell(source)
        import win32com.client  # type: ignore[import-not-found]
    except Exception:
        print("SAFETY STOP: empty-shell or native Excel preflight failed")
        return 2

    excel = None
    original = None
    candidate = None
    reopened = None
    created = False
    result = 2
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3

        original = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)
        if not bool(original.ReadOnly) or not bool(original.HasVBProject):
            raise RuntimeError("Source read-only/VBA preflight failed")
        _assert_headers(original)
        before = _snapshot_components(original)
        if DAILY_INPUT_MODULE not in before or MODULE_NAME not in before:
            raise RuntimeError("Required modules missing")
        components = original.VBProject.VBComponents
        daily = components.Item(DAILY_INPUT_MODULE)
        if int(daily.Type) != 1:
            raise RuntimeError("DAILY_INPUT is not a standard module")
        _validate_prepatched_daily_input(_component_source(daily))
        old_ledger = components.Item(MODULE_NAME)
        if int(old_ledger.Type) != 1 or before[MODULE_NAME][1] != ORIGINAL_LEDGER_SHA256:
            raise RuntimeError("Unrecognized original ledger module")

        expected_ledger = canonical_source(build_in_session_modern_ledger_vba(VBA_CODE))
        if "DailyRestoreNativeAccepted = False" not in expected_ledger:
            raise RuntimeError("Production Restore guard missing")
        if "vbObjectError + 2912" not in expected_ledger:
            raise RuntimeError("Restore guard fail-closed error missing")

        # Exclusive output creation guarantees no candidate can be overwritten.
        with output.open("xb") as destination:
            created = True
            with source.open("rb") as origin:
                shutil.copyfileobj(origin, destination)
        if _file_sha256(source) != expected_source_sha256.lower():
            raise RuntimeError("Source changed during copy")
        candidate = excel.Workbooks.Open(str(output), UpdateLinks=0, ReadOnly=False)
        if bool(candidate.ReadOnly) or not bool(candidate.HasVBProject):
            raise RuntimeError("Candidate not writable")
        _assert_headers(candidate)
        target_components = candidate.VBProject.VBComponents
        candidate_before = _snapshot_components(candidate)
        if candidate_before != before:
            raise RuntimeError("Copied workbook VBA differs from source")

        # Change only the ledger component in this NEW private copy. The
        # prepatched DAILY_INPUT source and all other modules stay untouched.
        target_components.Remove(target_components.Item(MODULE_NAME))
        replacement = target_components.Add(1)
        replacement.Name = MODULE_NAME
        replacement.CodeModule.AddFromString(expected_ledger)
        candidate.Save()
        candidate.Close(SaveChanges=False)
        candidate = None
        # Independently re-run the existing no-patient-data / empty-shell
        # structural preflight on the newly persisted private candidate.
        assert_clean_native_demo_shell(output)

        reopened = excel.Workbooks.Open(str(output), UpdateLinks=0, ReadOnly=True)
        if not bool(reopened.ReadOnly):
            raise RuntimeError("Candidate readback not read-only")
        _assert_headers(reopened)
        after = _snapshot_components(reopened)
        if set(after) != set(before):
            raise RuntimeError("VBA component identities changed")
        if any(after[name] != signature for name, signature in before.items() if name != MODULE_NAME):
            raise RuntimeError("Non-ledger VBA component changed")
        if after[MODULE_NAME][0] != 1 or not _persisted_ledger_matches(
            expected_ledger, _component_source(reopened.VBProject.VBComponents.Item(MODULE_NAME))
        ):
            raise RuntimeError("New ledger source did not persist semantically")
        if _file_sha256(source) != expected_source_sha256.lower():
            raise RuntimeError("Original source changed")
        result = 0
        print("V5_LEDGER_NEW_PRIVATE_CANDIDATE=GREEN")
        print("SOURCE_SHA256_UNCHANGED=YES")
        print("LEDGER_MODERN_A_L=YES")
        print("DAILY_INPUT_MODULE_UNCHANGED=YES")
        print("OTHER_VBA_MODULES_UNCHANGED=YES")
        print("LEDGER_MODULE_READBACK=CASE_INSENSITIVE_WITH_EXACT_LITERALS")
        print("NEW_CANDIDATE_CREATED=YES")
        print("MACROS_EXECUTED=NO")
        print("PRODUCTION_RESTORE_APPLY=NOT_INVOKED")
        print("OPERATIONAL_DEMO_ACCEPTANCE=NO")
    except Exception as exc:
        # Never disclose paths, VBA source or Excel exception content.
        print("V5_LEDGER_NEW_PRIVATE_CANDIDATE=SAFETY_STOP")
        print("ERROR_CLASS=" + type(exc).__name__)
        print("PRESERVE_CREATED_OUTPUT=" + ("YES" if created else "NOT_CREATED"))
        result = 2
    finally:
        for workbook in (reopened, candidate, original):
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--source-sha256", required=True)
    args = parser.parse_args(argv)
    return build_candidate(args.source, args.output, args.source_sha256)


if __name__ == "__main__":
    raise SystemExit(main())
