"""Read-only forensic inspection of ONE previously preserved failed V5 ledger candidate.

No workbook Save, macro execution, repairs, replacement, or VBA text disclosure.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from tools.build_h10_v5_ledger_private_candidate import (
    V5_BASENAME,
    ORIGINAL_LEDGER_SHA256,
    _assert_headers,
    _file_sha256,
    _snapshot_components,
    _component_source,
    _vba_sha256,
)
from rehab_excel.daily_change_ledger_in_place_vba import (
    MODULE_NAME,
    VBA_CODE,
)
from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba
from rehab_excel.trial_demo_native_seed import assert_clean_native_demo_shell
from tools.inspect_patient_program_vba_readback import canonical_source
from tools.diagnose_h10_v5_ledger_module_readonly import _module_literal_audit

REPORT_FIELDS = (
    "SOURCE_SHA256_UNCHANGED",
    "CANDIDATE_EMPTY_SHELL_PREFLIGHT",
    "SOURCE_COMPONENTS_READ",
    "CANDIDATE_COMPONENTS_READ",
    "MODULE_IDENTITIES_EQUAL",
    "NON_LEDGER_COMPONENTS_UNCHANGED",
    "SOURCE_LEDGER_ORIGINAL_MATCH",
    "CANDIDATE_LEDGER_ORIGINAL_MATCH",
    "CANDIDATE_LEDGER_EXPECTED_MATCH",
    "CANDIDATE_LEDGER_MODULE_STANDARD",
    "CANDIDATE_LEDGER_CASEFOLD_MATCH",
    "CANDIDATE_LEDGER_EXPECTED_LINES",
    "CANDIDATE_LEDGER_ACTUAL_LINES",
    "CANDIDATE_LEDGER_CHANGED_LINES",
    "CANDIDATE_LEDGER_CHANGED_LITERAL_LINES",
    "CANDIDATE_LEDGER_LITERALS_EXACT",
    "CANDIDATE_LEDGER_FIRST_DIFFERENCE_LINE",
    "CANDIDATE_HEADERS_MODERN_A_L",
)


def _paths(source_input: Path, candidate_input: Path) -> tuple[Path, Path]:
    source = source_input.resolve()
    candidate = candidate_input.resolve()
    if (
        source_input.is_symlink() or candidate_input.is_symlink()
        or not source.is_file() or not candidate.is_file()
        or source == candidate or source.parent != candidate.parent
        or source.parent.name != "DIOMIL_PRIVATE"
        or source.name != V5_BASENAME
        or source.suffix.casefold() != ".xlsm"
        or not candidate.name.startswith("DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_")
        or candidate.suffix.casefold() != ".xlsm"
        or ROOT in source.parents or ROOT in candidate.parents
    ):
        raise RuntimeError("Preserved private V5 and candidate required")
    return source, candidate


def _safe_clean_status(path: Path) -> str:
    try:
        assert_clean_native_demo_shell(path)
    except Exception:
        return "NO"
    return "YES"


def inspect(source_input: Path, candidate_input: Path, source_sha256: str) -> int:
    if sys.platform != "win32":
        print("SAFETY_STOP=WINDOWS_EXCEL_REQUIRED")
        return 2
    try:
        source, candidate = _paths(source_input, candidate_input)
        if len(source_sha256) != 64 or any(
            c not in "0123456789abcdef" for c in source_sha256.lower()
        ):
            raise RuntimeError("Invalid source SHA")
        if _file_sha256(source) != source_sha256.lower():
            raise RuntimeError("Source SHA mismatch")
        import win32com.client  # type: ignore[import-not-found]
    except Exception:
        print("SAFETY_STOP=PRIVATE_PATH_OR_SOURCE_IDENTITY")
        return 2

    values = {field: "NOT_CHECKED" for field in REPORT_FIELDS}
    values["SOURCE_SHA256_UNCHANGED"] = "YES"
    values["CANDIDATE_EMPTY_SHELL_PREFLIGHT"] = _safe_clean_status(candidate)
    excel = None
    original = None
    preserved = None
    stage = "EXCEL_START"
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3

        stage = "SOURCE_READONLY_OPEN"
        original = excel.Workbooks.Open(
            str(source), UpdateLinks=0, ReadOnly=True, AddToMru=False,
        )
        if not bool(original.ReadOnly) or not bool(original.HasVBProject):
            raise RuntimeError("Source not read-only or VBA absent")
        stage = "SOURCE_VBA_INVENTORY"
        source_components = _snapshot_components(original)
        values["SOURCE_COMPONENTS_READ"] = "YES"
        values["SOURCE_LEDGER_ORIGINAL_MATCH"] = (
            "YES" if source_components.get(MODULE_NAME, (None, None))[1]
            == ORIGINAL_LEDGER_SHA256 else "NO"
        )
        stage = "CANDIDATE_READONLY_OPEN"
        preserved = excel.Workbooks.Open(
            str(candidate), UpdateLinks=0, ReadOnly=True, AddToMru=False,
        )
        if not bool(preserved.ReadOnly) or not bool(preserved.HasVBProject):
            raise RuntimeError("Candidate not read-only or VBA absent")
        stage = "CANDIDATE_HEADERS"
        try:
            _assert_headers(preserved)
            values["CANDIDATE_HEADERS_MODERN_A_L"] = "YES"
        except Exception:
            values["CANDIDATE_HEADERS_MODERN_A_L"] = "NO"
        stage = "CANDIDATE_VBA_INVENTORY"
        candidate_components = _snapshot_components(preserved)
        values["CANDIDATE_COMPONENTS_READ"] = "YES"
        values["MODULE_IDENTITIES_EQUAL"] = (
            "YES" if set(source_components) == set(candidate_components) else "NO"
        )
        values["NON_LEDGER_COMPONENTS_UNCHANGED"] = (
            "YES" if {
                k: v for k, v in source_components.items() if k != MODULE_NAME
            } == {
                k: v for k, v in candidate_components.items() if k != MODULE_NAME
            } else "NO"
        )
        ledger_type, ledger_hash = candidate_components.get(MODULE_NAME, (None, None))
        expected_code = canonical_source(build_in_session_modern_ledger_vba(VBA_CODE))
        expected_sha = _vba_sha256(expected_code)
        ledger_component = preserved.VBProject.VBComponents.Item(MODULE_NAME)
        actual_code = canonical_source(_component_source(ledger_component))
        expected_lines = expected_code.splitlines()
        actual_lines = actual_code.splitlines()
        values["CANDIDATE_LEDGER_EXPECTED_LINES"] = str(len(expected_lines))
        values["CANDIDATE_LEDGER_ACTUAL_LINES"] = str(len(actual_lines))
        values["CANDIDATE_LEDGER_CASEFOLD_MATCH"] = (
            "YES" if [line.casefold() for line in expected_lines]
            == [line.casefold() for line in actual_lines] else "NO"
        )
        changed_lines, changed_literal_lines, literals_exact = _module_literal_audit(
            expected_code, actual_code
        )
        values["CANDIDATE_LEDGER_CHANGED_LINES"] = str(changed_lines)
        values["CANDIDATE_LEDGER_CHANGED_LITERAL_LINES"] = str(changed_literal_lines)
        values["CANDIDATE_LEDGER_LITERALS_EXACT"] = (
            "YES" if literals_exact else "NO"
        )
        first_difference = next(
            (
                index + 1
                for index in range(max(len(expected_lines), len(actual_lines)))
                if (expected_lines[index] if index < len(expected_lines) else None)
                != (actual_lines[index] if index < len(actual_lines) else None)
            ),
            0,
        )
        values["CANDIDATE_LEDGER_FIRST_DIFFERENCE_LINE"] = str(first_difference)
        values["CANDIDATE_LEDGER_ORIGINAL_MATCH"] = (
            "YES" if ledger_hash == ORIGINAL_LEDGER_SHA256 else "NO"
        )
        values["CANDIDATE_LEDGER_EXPECTED_MATCH"] = (
            "YES" if ledger_hash == expected_sha else "NO"
        )
        values["CANDIDATE_LEDGER_MODULE_STANDARD"] = (
            "YES" if ledger_type == 1 else "NO"
        )
        stage = "SOURCE_HASH_RECHECK"
        values["SOURCE_SHA256_UNCHANGED"] = (
            "YES" if _file_sha256(source) == source_sha256.lower() else "NO"
        )
        result = 0 if all(values[key] == "YES" for key in (
            "SOURCE_SHA256_UNCHANGED", "CANDIDATE_EMPTY_SHELL_PREFLIGHT",
            "SOURCE_COMPONENTS_READ", "CANDIDATE_COMPONENTS_READ",
            "MODULE_IDENTITIES_EQUAL", "NON_LEDGER_COMPONENTS_UNCHANGED",
            "SOURCE_LEDGER_ORIGINAL_MATCH", "CANDIDATE_LEDGER_EXPECTED_MATCH",
            "CANDIDATE_LEDGER_MODULE_STANDARD", "CANDIDATE_HEADERS_MODERN_A_L",
        )) else 3
        print("PRESERVED_LEDGER_CANDIDATE_FORENSIC=COMPLETE")
        for field in REPORT_FIELDS:
            print(field + "=" + values[field])
        print("WORKBOOKS_OPENED_READONLY=YES")
        print("MACROS_DISABLED=YES")
        print("WORKBOOKS_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("FORENSIC_RESULT=" + ("CONSISTENT_LEDGER_MODULE" if result == 0 else "MISMATCH"))
        return result
    except Exception as exc:
        # Fixed stage labels and exception class only: never disclose COM strings,
        # workbook values, source VBA, patient data or private paths.
        print("PRESERVED_LEDGER_CANDIDATE_FORENSIC=SAFETY_STOP")
        print("FAILURE_STAGE=" + stage)
        print("ERROR_CLASS=" + type(exc).__name__)
        for field in REPORT_FIELDS:
            print(field + "=" + values[field])
        print("WORKBOOKS_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        return 2
    finally:
        for wb in (preserved, original):
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--candidate", type=Path, required=True)
    parser.add_argument("--source-sha256", required=True)
    args = parser.parse_args(argv)
    return inspect(args.source, args.candidate, args.source_sha256)


if __name__ == "__main__":
    raise SystemExit(main())
