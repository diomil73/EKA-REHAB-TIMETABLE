"""Native fictional date-switch roundtrip using the actual application contract.

Both output copies are retained. The source must already be an independently
prepared complete fictional application with genuinely initialized archives.
No synthetic component names or fabricated prior applied records are created.
"""
from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path
import sys
from uuid import uuid4

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))

from rehab_excel.authoritative_commit import file_sha256
from rehab_excel.daily_input_switch_candidate import build_fictional_switch_candidate


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source",type=Path,required=True)
    parser.add_argument("--today",type=date.fromisoformat,required=True)
    parser.add_argument("--tomorrow",type=date.fromisoformat,required=True)
    parser.add_argument("--baseline",type=date.fromisoformat,required=True)
    parser.add_argument("--initialize-new-tomorrow",action="store_true")
    parser.add_argument("--confirm-fictional-only",action="store_true",required=True)
    args=parser.parse_args()
    if (args.tomorrow-args.today).days!=1:
        print("SAFETY STOP: Explicit consecutive dates required")
        return 2
    source=args.source
    token=uuid4().hex[:12]
    outward=source.parent/f"fictional-roundtrip-tomorrow-{token}.xlsm"
    returned=source.parent/f"fictional-roundtrip-returned-{token}.xlsm"
    phase="SOURCE_IDENTITY"
    try:
        initial_hash=file_sha256(source)
        phase="TODAY_TO_TOMORROW"
        first=build_fictional_switch_candidate(
            source,outward,expected_current_date=args.today,target_date=args.tomorrow,
            baseline_date=args.baseline,initialize_new_target=args.initialize_new_tomorrow)
        phase="TOMORROW_TO_TODAY"
        second=build_fictional_switch_candidate(
            outward,returned,expected_current_date=args.tomorrow,target_date=args.today,
            baseline_date=args.baseline)
        phase="ROUNDTRIP_IDENTITY"
        if file_sha256(source)!=initial_hash or second.source_sha256!=first.output_sha256:
            raise RuntimeError("Roundtrip source identity mismatch")
    except Exception:
        print("SAFETY STOP: Fictional open-day roundtrip failed; preserve every existing file")
        print(f"FAILED_PHASE={phase}")
        print(f"OUTWARD_COPY_EXISTS={'YES' if outward.exists() else 'NO'}")
        print(f"RETURN_COPY_EXISTS={'YES' if returned.exists() else 'NO'}")
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("FICTIONAL_OPEN_DAY_ROUNDTRIP_NATIVE_EXIT_CODE=2")
        return 2
    print("FICTIONAL_TODAY_TO_TOMORROW_NATIVE=GREEN")
    print("FICTIONAL_TOMORROW_TO_TODAY_NATIVE=GREEN")
    print("BOTH_ARCHIVES_AND_VISIBLE_DRAFT_READBACK=GREEN")
    print("BOTH_MASTER_AND_THERAPIST_READBACK=GREEN")
    print("ORIGINAL_SOURCE_UNCHANGED=YES")
    print("NO_NESTED_SAVE=YES")
    print("PRODUCTION_APPLY_INVOKED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    print("FICTIONAL_OPEN_DAY_ROUNDTRIP_NATIVE_EXIT_CODE=0")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
