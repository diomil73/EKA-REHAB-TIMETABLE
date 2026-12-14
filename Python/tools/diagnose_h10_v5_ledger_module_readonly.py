from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_change_ledger_in_place_vba import (
    HEADERS,
    MODULE_NAME,
    VBA_CODE,
)
from rehab_excel.daily_restore_in_session_vba import (
    build_in_session_modern_ledger_vba,
)
from tools.inspect_patient_program_vba_readback import canonical_source, compare_source


def _sha256(text: str) -> str:
    return hashlib.sha256(canonical_source(text).encode("utf-8")).hexdigest()


def _vba_quoted_literals(line: str) -> tuple[str, ...]:
    """Collect quoted VBA string literals without logging their contents.

    The apostrophe starts a comment outside strings; paired double-quotes
    inside strings represent an escaped quote. Unterminated strings are
    retained conservatively, so they cannot silently count as unchanged.
    """
    literals: list[str] = []
    position = 0
    while position < len(line):
        char = line[position]
        if char == "'":
            break
        if char != '"':
            position += 1
            continue
        start = position
        position += 1
        terminated = False
        while position < len(line):
            if line[position] != '"':
                position += 1
                continue
            if position + 1 < len(line) and line[position + 1] == '"':
                position += 2
                continue
            position += 1
            terminated = True
            break
        literals.append(line[start:position] if terminated else "<UNTERMINATED>" + line[start:])
    return tuple(literals)


def _module_literal_audit(expected: str, actual: str) -> tuple[int, int, bool]:
    """Count changed lines and changed quoted literals without exposing VBA."""
    expected_lines = canonical_source(expected).splitlines()
    actual_lines = canonical_source(actual).splitlines()
    if len(expected_lines) != len(actual_lines):
        return max(len(expected_lines), len(actual_lines)), -1, False
    changed = 0
    literal_changed = 0
    for expected_line, actual_line in zip(expected_lines, actual_lines):
        if expected_line == actual_line:
            continue
        changed += 1
        if _vba_quoted_literals(expected_line) != _vba_quoted_literals(actual_line):
            literal_changed += 1
    return changed, literal_changed, literal_changed == 0


def inspect_candidate(workbook_path: Path) -> int:
    path = workbook_path.resolve()
    if (
        workbook_path.is_symlink()
        or not path.is_file()
        or path.suffix.casefold() != ".xlsm"
        or path == REPO_ROOT
        or REPO_ROOT in path.parents
    ):
        print("SAFETY STOP: an existing private XLSM candidate is required")
        return 2
    if sys.platform != "win32":
        print("SAFETY STOP: Windows + native Excel is required")
        return 2

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        print("SAFETY STOP: pywin32 is required")
        return 2

    excel = None
    workbook = None
    result = 2
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        # msoAutomationSecurityForceDisable. Set before opening the candidate.
        excel.AutomationSecurity = 3
        workbook = excel.Workbooks.Open(
            str(path),
            UpdateLinks=0,
            ReadOnly=True,
            AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise RuntimeError("Excel did not open the candidate read-only")
        if not bool(workbook.HasVBProject):
            raise RuntimeError("Candidate has no VBA project")

        ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
        actual_headers = tuple(
            str(ledger.Cells(1, col).Value or "").strip()
            for col in range(1, len(HEADERS) + 1)
        )
        headers_match = actual_headers == HEADERS

        components = workbook.VBProject.VBComponents
        try:
            component = components.Item(MODULE_NAME)
        except Exception:
            component = components(MODULE_NAME)
        code_module = component.CodeModule
        line_count = int(code_module.CountOfLines)
        actual_source = str(code_module.Lines(1, line_count)) if line_count else ""
        # Match the module actually installed by install_daily_change_ledger,
        # not its pre-transform template. The normal installer applies the
        # reviewed in-session Restore bridge before writing VBComponents.
        expected_source = canonical_source(build_in_session_modern_ledger_vba(VBA_CODE))
        actual_canonical = canonical_source(actual_source)
        comparison = compare_source(expected_source, actual_canonical)
        casefold_match = (
            [line.casefold() for line in comparison["expected_lines"]]
            == [line.casefold() for line in comparison["actual_lines"]]
        )
        source_match = bool(comparison["matches"])
        changed_lines, changed_literal_lines, quoted_literals_exact = (
            _module_literal_audit(expected_source, actual_canonical)
        )

        print("H10_V5_LEDGER_MODULE_DIAGNOSTIC=COMPLETE")
        print("WORKBOOK_OPEN_READONLY=YES")
        print("MACROS_DISABLED=YES")
        print(f"LEDGER_HEADERS_MODERN_A_L={'YES' if headers_match else 'NO'}")
        print(f"MODULE_PRESENT={MODULE_NAME}")
        print(f"MODULE_SOURCE_MATCH={'YES' if source_match else 'NO'}")
        print(f"MODULE_SOURCE_CASE_INSENSITIVE_MATCH={'YES' if casefold_match else 'NO'}")
        print(f"MODULE_CHANGED_LINES={changed_lines}")
        print(f"MODULE_QUOTED_LITERAL_CHANGED_LINES={changed_literal_lines}")
        print(f"MODULE_QUOTED_LITERALS_EXACT={'YES' if quoted_literals_exact else 'NO'}")
        print(f"EXPECTED_MODULE_LINES={len(expected_source.splitlines())}")
        print(f"ACTUAL_MODULE_LINES={len(actual_canonical.splitlines())}")
        print(f"EXPECTED_MODULE_SHA256={_sha256(expected_source)}")
        print(f"ACTUAL_MODULE_SHA256={_sha256(actual_canonical)}")
        if not source_match:
            for key in (
                "first_difference_line",
                "first_difference_column",
                "expected_character",
                "actual_character",
                "expected_line",
                "actual_line",
            ):
                if key in comparison:
                    print(f"{key.upper()}={comparison[key]!r}")
            line = comparison.get("first_difference_line")
            if isinstance(line, int):
                expected_lines = comparison["expected_lines"]
                actual_lines = comparison["actual_lines"]
                for context_line in range(max(1, line - 2), line + 3):
                    expected_value = (
                        expected_lines[context_line - 1]
                        if context_line <= len(expected_lines) else "<NO LINE>"
                    )
                    actual_value = (
                        actual_lines[context_line - 1]
                        if context_line <= len(actual_lines) else "<NO LINE>"
                    )
                    print(f"CONTEXT_LINE_{context_line}_EXPECTED={expected_value!r}")
                    print(f"CONTEXT_LINE_{context_line}_ACTUAL={actual_value!r}")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        result = 0 if headers_match and source_match else 3
        print(f"H10_V5_LEDGER_MODULE_STATUS={'GREEN' if result == 0 else 'MISMATCH'}")
    except Exception as exc:
        # COM exception text can embed paths, workbook cell values or patient data.
        # Report only the bounded exception class, never the exception message.
        print("H10_V5_LEDGER_MODULE_DIAGNOSTIC=SAFETY_STOP")
        print(f"ERROR_CLASS={type(exc).__name__}")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        result = 2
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
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Read-only, macro-disabled identity check for the V5 modern A:L ledger module"
    )
    parser.add_argument("--workbook", required=True, type=Path)
    args = parser.parse_args(argv)
    return inspect_candidate(args.workbook)


if __name__ == "__main__":
    raise SystemExit(main())
