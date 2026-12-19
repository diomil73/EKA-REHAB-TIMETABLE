"""Complete the new terminal reconstruction using existing fictional evidence.

No new fault injection, Excel Save, VBA operation or production Apply.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_terminal_reconstruction import (
    reconstruct_verified_terminal_candidate,
)
from tools.diagnose_disposable_full_workbook_recovery_native import (
    _excel, _verify_fictional_business,
)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--evidence-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        folder = args.evidence_dir.resolve(strict=True)
        if (args.evidence_dir.is_symlink() or not folder.is_dir()
                or not folder.name.startswith("DIOMIL_SYNTHETIC_ROLLBACK_")
                or folder.parent != (ROOT / "Excel" / "previews").resolve()):
            raise ValueError("Isolated fictional evidence directory required")
        snapshot = folder / "fictional-prepared-snapshot.xlsm"
        candidate = folder / "fictional-recovery-candidate.xlsm"
        witness = folder / "fictional-rollback-terminal-native.xlsm"
        output = folder / "fictional-rollback-terminal-reconstructed.xlsm"
        # This digest only binds the preserved fictional input during this run.
        # It is NOT a trusted operational receipt.
        digest = file_sha256(snapshot)
        result = reconstruct_verified_terminal_candidate(
            snapshot, candidate, witness, output,
            expected_snapshot_sha256=digest, require_vba=False,
        )
        _verify_fictional_business(output, _excel, fault_expected=False)
        if file_sha256(output) != result.output_sha256:
            raise RuntimeError("Reconstructed evidence changed")
    except Exception:
        print("SAFETY STOP: FICTIONAL TERMINAL RECONSTRUCTION FAILED")
        print("PRESERVE_ALL_EVIDENCE=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("FICTIONAL_TERMINAL_RECONSTRUCTION=GREEN")
    print("EXISTING_NATIVE_WITNESS_JOURNAL_READBACK=GREEN")
    print("NONJOURNAL_PACKAGE_MEMBERS_MATCHED=" + str(result.nonjournal_members_matched))
    print("FINAL_NATIVE_READONLY_REOPEN=GREEN")
    print("FICTIONAL_BUSINESS_READBACK=GREEN")
    print("EXCEL_SAVE_REPEATED=NO")
    print("OPERATION_LEVEL_VBA_ROLLBACK=NOT_TESTED")
    print("PRODUCTION_APPLY_INVOKED=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
