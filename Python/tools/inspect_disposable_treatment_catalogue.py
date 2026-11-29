from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import zipfile

from openpyxl import load_workbook


REPO_ROOT = Path(__file__).resolve().parents[2]
EXPECTED_PLANNER_FIELDS = {
    "ΦΘ": ("ΦΘ_Ώρα", "ΦΘ_Ημέρες", "ΦΘ_Θεραπευτής"),
    "Ρομποτικό": ("Ρομποτικό_Ώρα", "Ρομποτικό_Ημέρες", "Ρομποτικό_Θεραπευτής"),
    "Ανακλινόμενο": ("Ανακλινόμενο_Ώρα", "Ανακλινόμενο_Ημέρες"),
    "Πισίνα": ("Πισίνα_Ώρα", "Πισίνα_Ημέρες"),
    "Εργο": ("Εργο_Ώρα", "Εργο_Ημέρες", "Εργο_Θεραπευτής"),
    "Λογο": ("Λογο_Ώρα", "Λογο_Ημέρες", "Λογο_Θεραπευτής"),
    "ΕΦΑ": ("ΕΦΑ_Ώρα", "ΕΦΑ_Ημέρες"),
    "Ψυχ": ("Ψυχ_Ώρα", "Ψυχ_Ημέρες", "Ψυχ_Ψυχολόγος"),
}


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _clean(value: object) -> str:
    return "" if value is None else str(value).strip()


def _row_count(ws, *, first_data_row: int = 2) -> int:
    count = 0
    for row in ws.iter_rows(min_row=first_data_row, values_only=True):
        if any(value is not None and _clean(value) for value in row):
            count += 1
    return count


def inspect_workbook(path: Path) -> dict[str, object]:
    """Return only schema/catalogue labels and aggregate row counts; never patient values."""
    source = path.resolve(strict=True)
    before = _sha256(source)
    keep_vba = source.suffix.casefold() == ".xlsm"
    wb = load_workbook(
        source, read_only=True, data_only=False, keep_vba=keep_vba
    )
    try:
        required = {"SETTINGS", "PATIENT_PLANNER"}
        missing = sorted(required - set(wb.sheetnames))
        if missing:
            raise ValueError("Required application sheets are missing")
        settings = wb["SETTINGS"]
        planner = wb["PATIENT_PLANNER"]

        catalogue = []
        for row in settings.iter_rows(
            min_row=2, min_col=5, max_col=5, values_only=True
        ):
            label = _clean(row[0])
            if label and label not in catalogue:
                catalogue.append(label)

        psychologist_count = 0
        if settings.max_column >= 9:
            psychologist_count = sum(
                1 for row in settings.iter_rows(
                    min_row=2, min_col=9, max_col=9, values_only=True
                ) if _clean(row[0])
            )

        header_values = next(
            planner.iter_rows(min_row=1, max_row=1, values_only=True), ()
        )
        headers = [_clean(value) for value in header_values]
        header_set = {value for value in headers if value}
        duplicates = sorted(
            value for value in header_set if headers.count(value) > 1
        )

        treatment_schema = {}
        for treatment, required_headers in EXPECTED_PLANNER_FIELDS.items():
            treatment_schema[treatment] = {
                "headers_present": [
                    header for header in required_headers if header in header_set
                ],
                "headers_missing": [
                    header for header in required_headers if header not in header_set
                ],
            }

        weekly_slots = None
        if "PROGRAM_WEEKLY_SLOTS" in wb.sheetnames:
            slots_ws = wb["PROGRAM_WEEKLY_SLOTS"]
            slots_headers = next(
                slots_ws.iter_rows(min_row=1, max_row=1, values_only=True), ()
            )
            weekly_slots = {
                "headers": [_clean(value) for value in slots_headers if _clean(value)],
                "data_rows": _row_count(slots_ws),
            }

        patient_rows = (
            _row_count(wb["PATIENTS"])
            if "PATIENTS" in wb.sheetnames else None
        )
        planner_rows = _row_count(planner)
        vba_present = False
        if keep_vba:
            with zipfile.ZipFile(source, "r") as archive:
                vba_present = any(
                    name.casefold() == "xl/vbaproject.bin"
                    for name in archive.namelist()
                )

        after = _sha256(source)
        return {
            "workbook_suffix": source.suffix.casefold(),
            "sheet_count": len(wb.sheetnames),
            "settings_treatment_catalogue": catalogue,
            "psychologists_column_i_nonempty_count": psychologist_count,
            "patient_planner_data_rows": planner_rows,
            "patients_registry_data_rows": patient_rows,
            "patient_planner_duplicate_headers": duplicates,
            "treatment_planner_schema": treatment_schema,
            "program_weekly_slots": weekly_slots,
            "vba_project_present": vba_present,
            "sha256_before": before,
            "sha256_after": after,
            "source_unchanged": before == after,
        }
    finally:
        wb.close()


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Read-only, privacy-safe inspection of treatment catalogue and "
            "PATIENT_PLANNER schema in one disposable preview XLSM."
        )
    )
    parser.add_argument("--source", type=Path, required=True)
    args = parser.parse_args()

    preview_root = (REPO_ROOT / "Excel" / "previews").resolve()
    try:
        source = args.source.resolve(strict=True)
        source.relative_to(preview_root)
    except (OSError, ValueError):
        print("SAFETY STOP: source must be an existing file inside Excel/previews")
        return 2

    if source.suffix.casefold() != ".xlsm":
        print("SAFETY STOP: source must be an XLSM disposable preview")
        return 2

    try:
        report = inspect_workbook(source)
    except Exception as exc:
        print(f"SAFETY STOP: {type(exc).__name__}")
        return 2

    print("DISPOSABLE TREATMENT CATALOGUE READONLY AUDIT")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if not report["source_unchanged"]:
        print("SAFETY STOP: source workbook changed during inspection")
        return 2
    print("NO PATIENT NAMES OR IDENTIFIERS WERE EMITTED")
    print("NO MACROS EXECUTED; NO WORKBOOK SAVED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
