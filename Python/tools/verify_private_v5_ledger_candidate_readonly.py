"""Independently verify the private V5 ledger candidate without writing to Excel.

Checks the *published* candidate's file/package and live native application
contract, and confirms the immutable V5 source has not changed.  This is a
technical preflight, not clinical privacy or operational acceptance.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import sys
from zipfile import ZipFile, BadZipFile

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.application_contract import (
    ApplicationContractError, REQUIRED_APP_COMPONENTS, REQUIRED_APP_SHEETS,
    assert_application_contract,
)
from rehab_excel.trial_demo_native_seed import assert_clean_native_demo_shell

EXPECTED_SOURCE_SHA = "dbe6faafc87548502afa58a0d095b419f7a209f3c1e69e75d66ed04921eef958"
EXPECTED_CANDIDATE_SHA = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"


class CandidateVerificationError(RuntimeError):
    pass


def sha(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def validate_paths(source: Path, candidate: Path, private_root: Path) -> tuple[Path, Path]:
    root = private_root.resolve()
    src = source.resolve()
    dst = candidate.resolve()
    if (root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or source.is_symlink() or candidate.is_symlink()
            or not src.is_file() or not dst.is_file()
            or src.suffix.casefold() != ".xlsm"
            or dst.suffix.casefold() != ".xlsm"
            or src.parent != root or dst.parent != root
            or src == dst or REPO_ROOT in src.parents or REPO_ROOT in dst.parents):
        raise CandidateVerificationError("private_workbook_paths_invalid")
    if sha(src) != EXPECTED_SOURCE_SHA:
        raise CandidateVerificationError("original_v5_hash_mismatch")
    if sha(dst) != EXPECTED_CANDIDATE_SHA:
        raise CandidateVerificationError("candidate_hash_mismatch")
    return src, dst


def inspect_packages(original: Path, candidate: Path) -> tuple[int, int]:
    """A VBA update must not remove Office package members or macros."""
    try:
        with ZipFile(original) as before, ZipFile(candidate) as after:
            left = set(before.namelist())
            right = set(after.namelist())
            if left != right:
                raise CandidateVerificationError("office_package_member_set_changed")
            if "xl/vbaProject.bin" not in right:
                raise CandidateVerificationError("candidate_vba_binary_missing")
            unchanged = sum(
                1 for name in left if before.getinfo(name).CRC == after.getinfo(name).CRC
                and before.getinfo(name).file_size == after.getinfo(name).file_size
            )
            return len(left), unchanged
    except (BadZipFile, OSError):
        raise CandidateVerificationError("unreadable_office_package") from None


def classify_application_contract_error(error: ApplicationContractError) -> tuple[str, str]:
    """Expose only predetermined schema/module identifiers, never COM paths/data."""
    message = str(error)
    component_prefix = (
        "Workbook is not a complete application artifact; missing VBA component(s): "
    )
    sheet_prefix = (
        "Workbook is not a complete application artifact; missing required sheet(s): "
    )
    if message.startswith(component_prefix):
        names = tuple(part.strip() for part in message[len(component_prefix):].split(","))
        if names and all(name in REQUIRED_APP_COMPONENTS for name in names):
            return "MISSING_REQUIRED_VBA_COMPONENTS", ",".join(names)
    if message.startswith(sheet_prefix):
        names = tuple(part.strip() for part in message[len(sheet_prefix):].split(","))
        if names and all(name in REQUIRED_APP_SHEETS for name in names):
            return "MISSING_REQUIRED_SHEETS", ",".join(names)
    known = {
        "Workbook has no VBA project": "MISSING_VBA_PROJECT",
        "Could not inspect VBA components. Enable Trust access to the VBA project object model.": "VBA_OBJECT_MODEL_UNAVAILABLE",
        "Could not verify embedded ledger VBA identity": "LEDGER_MODULE_READBACK_UNAVAILABLE",
        "Embedded DAILY_CHANGE_LEDGER VBA source identity mismatch": "LEDGER_MODULE_IDENTITY_MISMATCH",
        "Workbook is not a complete application artifact; OUTPATIENT_SCHEDULE header schema is invalid": "OUTPATIENT_HEADER_MISMATCH",
        "Workbook is not a complete application artifact; DAILY_CHANGE_LEDGER header schema is invalid": "LEDGER_HEADER_MISMATCH",
    }
    return known.get(message, "UNCLASSIFIED_APPLICATION_CONTRACT_FAILURE"), "NONE"


def verify(source: Path, candidate: Path, private_root: Path) -> int:
    if sys.platform != "win32":
        raise CandidateVerificationError("native_windows_excel_required")
    src, dst = validate_paths(source, candidate, private_root)
    member_count, unchanged_count = inspect_packages(src, dst)

    # Read-only structural preflight does not execute workbook macros.
    assert_clean_native_demo_shell(dst)
    print("CANDIDATE_CLEAN_SHELL_PREFLIGHT=GREEN")

    # Native COM read-only, security=ForceDisable, via the approved contract.
    report = assert_application_contract(dst)
    if "modDailyChangeLedger" not in report.component_names:
        raise CandidateVerificationError("ledger_module_missing")
    print("CANDIDATE_APPLICATION_CONTRACT=GREEN")
    print("CANDIDATE_LEDGER_MODULE_IDENTITY=GREEN")
    print(f"OFFICE_PACKAGE_MEMBERS={member_count}")
    print(f"UNCHANGED_PACKAGE_MEMBERS={unchanged_count}")
    if sha(src) != EXPECTED_SOURCE_SHA or sha(dst) != EXPECTED_CANDIDATE_SHA:
        raise CandidateVerificationError("workbook_changed_during_verification")
    print("V5_LEDGER_CANDIDATE_VERIFY=GREEN")
    print("ORIGINAL_V5_HASH_UNCHANGED=YES")
    print("CANDIDATE_HASH_UNCHANGED=YES")
    print("WORKBOOK_SAVED=NO")
    print("MACROS_EXECUTED=NO")
    print("APPLY_RESTORE_INVOKED=NO")
    print("PRIVACY_ACCEPTANCE=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--candidate", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        return verify(args.source, args.candidate, args.private_root)
    except Exception as exc:
        # Never output exception text unless mapped to fixed, non-clinical tokens.
        if isinstance(exc, ApplicationContractError):
            reason, detail = classify_application_contract_error(exc)
        elif isinstance(exc, CandidateVerificationError):
            reason, detail = str(exc), "NONE"
        else:
            reason, detail = type(exc).__name__, "NONE"
        print("V5_LEDGER_CANDIDATE_VERIFY=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("SAFE_CONTRACT_DETAIL=" + detail)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
