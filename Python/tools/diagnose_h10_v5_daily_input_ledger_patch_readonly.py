"""Read-only, macro-disabled preflight for the V5 DAILY_INPUT ledger installer patch.

No workbook content, VBA source, clinical values or private paths are printed.
This does not install modules or approve a final demo workbook.
"""
from __future__ import annotations

import argparse
import ast
import inspect
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_change_ledger_in_place_vba import (
    HEADERS,
    MODULE_NAME,
    patch_daily_input_for_ledger,
)
from tools.inspect_patient_program_vba_readback import canonical_source

DAILY_INPUT_MODULE = "modDailyInputAction"


def _installer_marker_literals() -> dict[str, str]:
    """Recover exact old/new patch markers from the canonical production patcher.

    No second hardcoded set of snippets can drift from the actual installer.
    """
    tree = ast.parse(inspect.getsource(patch_daily_input_for_ledger))
    literals = {}
    for node in ast.walk(tree):
        if not isinstance(node, ast.Assign) or not isinstance(node.value, ast.Constant):
            continue
        if not isinstance(node.value.value, str):
            continue
        for target in node.targets:
            if isinstance(target, ast.Name):
                literals[target.id] = node.value.value
    required = (
        "old_preflight", "new_preflight", "old_apply", "new_apply",
        "rollback_marker", "rollback_replacement",
        "error_marker", "error_replacement",
        "normalized_refresh_marker", "normalized_refresh_replacement",
        "base_refresh_marker", "base_refresh_replacement",
    )
    if any(not literals.get(name) for name in required):
        raise RuntimeError("Canonical installer marker definitions are incomplete")
    return {name: literals[name] for name in required}


def classify_installer_markers(source: str) -> dict[str, str]:
    """Classify exact source anchors, without emitting workbook VBA or values."""
    markers = _installer_marker_literals()
    normalized = source.replace("\\r\\n", "\\n").replace("\\r", "\\n")
    groups = {
        "PREFLIGHT": ("old_preflight", "new_preflight"),
        "APPLY": ("old_apply", "new_apply"),
        "ROLLBACK_FILTER": ("rollback_marker", "rollback_replacement"),
        "ROLLBACK_RECOVERY": ("error_marker", "error_replacement"),
    }
    states = {}
    for group, (old, new) in groups.items():
        old_seen = markers[old] in normalized
        new_seen = markers[new] in normalized
        states[group] = (
            "BOTH" if old_seen and new_seen
            else "OLD" if old_seen
            else "PATCHED" if new_seen
            else "ABSENT"
        )
    old_refresh = any(
        markers[key] in normalized
        for key in ("normalized_refresh_marker", "base_refresh_marker")
    )
    new_refresh = any(
        markers[key] in normalized
        for key in ("normalized_refresh_replacement", "base_refresh_replacement")
    )
    states["REFRESH"] = (
        "BOTH" if old_refresh and new_refresh
        else "OLD" if old_refresh
        else "PATCHED" if new_refresh
        else "ABSENT"
    )
    return states


def inspect_candidate(path_input: Path) -> int:
    path = path_input.resolve()
    if (
        path_input.is_symlink()
        or not path.is_file()
        or path.suffix.casefold() != ".xlsm"
        or path == REPO_ROOT
        or REPO_ROOT in path.parents
    ):
        print("SAFETY STOP: existing private XLSM outside repository required")
        return 2
    if sys.platform != "win32":
        print("SAFETY STOP: Windows and native Excel required")
        return 2

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        print("SAFETY STOP: pywin32 required")
        return 2

    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3  # Force-disable before any workbook Open.
        workbook = excel.Workbooks.Open(
            str(path),
            UpdateLinks=0,
            ReadOnly=True,
            AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly) or not bool(workbook.HasVBProject):
            raise RuntimeError("Workbook read-only/VBA identity preflight failed")

        ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
        headers_match = all(
            not bool(ledger.Cells(1, col).HasFormula)
            and ledger.Cells(1, col).Value2 == expected
            for col, expected in enumerate(HEADERS, start=1)
        )
        # Reject a mixed A:L / A:S layout without inspecting patient rows.
        headers_match = (
            headers_match and ledger.Cells(1, len(HEADERS) + 1).Value2 in (None, "")
            and int(ledger.Visible) == 2  # xlSheetVeryHidden
        )

        components = workbook.VBProject.VBComponents
        module = components.Item(DAILY_INPUT_MODULE)
        if int(module.Type) != 1:  # vbext_ct_StdModule
            raise RuntimeError("DAILY_INPUT component is not a standard module")
        count = int(module.CodeModule.CountOfLines)
        source = str(module.CodeModule.Lines(1, count)) if count else ""
        patched = None
        try:
            patched = patch_daily_input_for_ledger(source)
        except RuntimeError:
            pass  # Existing module is not compatible; never modify it.

        marker_states = classify_installer_markers(source)
        patchable = patched is not None
        changed = patchable and canonical_source(patched) != canonical_source(source)
        # Match the canonical installer's prerequisite without installing it.
        print("H10_V5_DAILY_INPUT_LEDGER_PATCH_DIAGNOSTIC=COMPLETE")
        print("WORKBOOK_OPEN_READONLY=YES")
        print("MACROS_DISABLED=YES")
        print("LEDGER_HEADERS_MODERN_A_L=" + ("YES" if headers_match else "NO"))
        print("DAILY_INPUT_MODULE_PRESENT=YES")
        for stage, state in marker_states.items():
            print("DAILY_INPUT_MARKER_" + stage + "=" + state)
        print("DAILY_INPUT_PATCH_MARKERS_COMPATIBLE=" + ("YES" if patchable else "NO"))
        print("DAILY_INPUT_PATCH_WOULD_CHANGE_MODULE=" + ("YES" if changed else "NO"))
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        ok = headers_match and patchable and changed
        result = 0 if ok else 3
        print("H10_V5_DAILY_INPUT_PATCH_PREFLIGHT=" + ("GREEN" if ok else "MISMATCH"))
        return result
    except Exception as exc:
        # COM exception messages and VBA bodies can expose private workbook data.
        print("H10_V5_DAILY_INPUT_PATCH_PREFLIGHT=SAFETY_STOP")
        print("ERROR_CLASS=" + type(exc).__name__)
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        return 2
    finally:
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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", required=True, type=Path)
    args = parser.parse_args(argv)
    return inspect_candidate(args.workbook)


if __name__ == "__main__":
    raise SystemExit(main())
