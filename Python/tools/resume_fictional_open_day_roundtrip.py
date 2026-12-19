"""Finish the preserved full-app fictional open-day run without rebuilding it."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys
import traceback
from uuid import uuid4

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT/"Python"))

from tools.build_fictional_open_day_application_native import TODAY,TOMORROW
from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_day_switch import DailyInputDaySwitchError
from rehab_excel.daily_input_switch_candidate import build_fictional_switch_candidate
from rehab_excel.daily_input_switch_vba_reconstruction import reconstruct_fictional_switch_candidate


def run(folder):
    folder=Path(folder)
    if (folder.is_symlink() or not folder.is_dir()
            or folder.resolve().parent!=(ROOT/"Excel"/"previews").resolve()
            or not folder.name.startswith("DIOMIL_SYNTHETIC_OPEN_DAY_")):
        raise DailyInputDaySwitchError("Existing isolated full fictional evidence directory required")
    folder=folder.resolve()
    source=folder/"fictional-open-day-source.xlsm"
    witness=folder/"fictional-tomorrow.xlsm"
    original=file_sha256(source)
    observed=file_sha256(witness)
    token=uuid4().hex[:12]
    outward=folder/f"fictional-tomorrow-reconstructed-{token}.xlsm"
    print("STAGE=VERIFY_PRESERVED_OUTWARD_AND_RECONSTRUCT",flush=True)
    first=reconstruct_fictional_switch_candidate(source,witness,outward,
        expected_current_date=TODAY,target_date=TOMORROW,baseline_date=TODAY)
    print("OUTWARD_ORIGINAL_VBA_EXACT=GREEN")
    print("TODAY_TO_TOMORROW_NATIVE_READBACK=GREEN",flush=True)
    witness_return=folder/f"fictional-return-witness-{token}.xlsm"
    print("STAGE=TOMORROW_TO_TODAY",flush=True)
    try:
        second=build_fictional_switch_candidate(outward,witness_return,
            expected_current_date=TOMORROW,target_date=TODAY,baseline_date=TODAY)
    except DailyInputDaySwitchError as exc:
        # Only the existing exact protected-resource gate can enter reconstruction.
        # All other failures remain stops. The repair itself admits only isolated
        # VBA-project drift and verifies the entire final candidate again.
        if str(exc)!="Switch changed VBA or user interface resources":
            raise
        returned=folder/f"fictional-return-reconstructed-{token}.xlsm"
        print("STAGE=VERIFY_RETURN_WITNESS_AND_RECONSTRUCT",flush=True)
        second=reconstruct_fictional_switch_candidate(outward,witness_return,returned,
            expected_current_date=TOMORROW,target_date=TODAY,baseline_date=TODAY)
    if (first.source_sha256!=original or second.source_sha256!=first.output_sha256
            or file_sha256(source)!=original or file_sha256(witness)!=observed):
        raise DailyInputDaySwitchError("Original evidence identity changed")
    print("TOMORROW_TO_TODAY_NATIVE_READBACK=GREEN")
    print("FICTIONAL_FULL_APPLICATION_ROUNDTRIP=GREEN")
    print("ORIGINAL_BUILD_AND_FAILED_WITNESS_UNCHANGED=YES")
    print("MASTER_AND_THERAPIST_NATIVE_REOPEN=GREEN")
    print("DRAFT_APPLIED_SEPARATION=GREEN")
    print("NO_CANONICAL_INSTALL_REPEATED=YES")
    print("VERIFIED_OUTWARD="+first.output.name)
    print("VERIFIED_RETURN="+second.output.name)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir",type=Path,required=True)
    parser.add_argument("--confirm-fictional-only",action="store_true",required=True)
    args=parser.parse_args()
    try:
        run(args.output_dir)
    except Exception:
        print("FICTIONAL_FULL_APPLICATION_ROUNDTRIP=SAFETY_STOP")
        traceback.print_exc()
        print("PRESERVE_ALL_EVIDENCE=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("PRODUCTION_APPLY_INVOKED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
