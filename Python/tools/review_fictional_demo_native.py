"""Visual review of previously accepted fictional Excel snapshots, NOT Apply.

No rebuild, business stage, new journal phase, signature or promotion. Fixed
inventory only; exact separate byte copies, macro-disabled/read-only native
Excel. These are two different scenarios, not copies of a live shared source.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import sys
import traceback
from uuid import uuid4
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from rehab_excel.daily_input_phase_handoff import _Evidence

INVENTORY = (
    ("01_two_open_days_today.xlsm",
     "DIOMIL_SYNTHETIC_OPEN_DAY_20261219_200206_032/fictional-return-reconstructed-49bf0895921c.xlsm"),
    ("02_two_open_days_tomorrow.xlsm",
     "DIOMIL_SYNTHETIC_OPEN_DAY_20261219_200206_032/fictional-tomorrow-reconstructed-49bf0895921c.xlsm"),
    ("03_intraday_restored_before_new_cover.xlsm",
     "DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66/fictional-restored-reconstructed.xlsm"),
    ("04_intraday_new_cover_0830.xlsm",
     "DIOMIL_SYNTHETIC_ARCHIVE_8a46227f65f6/fictional-applied-archive-reconstructed.xlsm"),
)
MARKER_SHEET = "_DIOMIL_SYNTHETIC_PROVENANCE"
REQUIRED = {"DAILY_INPUT", "MASTER_SCHEDULE", "THERAPIST_DAILY",
            "OUTPATIENT_SCHEDULE", "DAILY_CHANGE_LEDGER", "DAILY_INPUT_DRAFTS",
            "DAILY_INPUT_APPLIED", "DAILY_INPUT_JOURNAL"}
README = """DIOMIL - FICTIONAL VISUAL REVIEW ONLY

01/02: independent snapshots from the accepted today/tomorrow roundtrip.
03/04: independent snapshots from the later intraday restore/replan and new
08:30 replacement scenario. They are NOT the same scenario as 01/02.

Inspect MASTER_SCHEDULE, THERAPIST_DAILY and DAILY_INPUT using sheet tabs.
All dates and identities are synthetic. Excel opens read-only, macros disabled.
Do not enable macros, edit, save, combine or distribute these snapshots.
The native dates are fixture dates, not the current calendar date.
Apply, interactive date switching, operator forms and end-of-day finalization
are NOT enabled or accepted by this visual review.
"""


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


def validate_snapshot(data):
    """Provenance and visible surface only, not a new business verification."""
    with ZipFile(BytesIO(data)) as archive:
        members = archive.namelist()
        require(len(members) == len(set(members)) and "xl/vbaProject.bin" in members,
                "Invalid or incomplete XLSM package")
        require(not any(n.casefold().startswith(("xl/externallinks/", "xl/querytables/",
                                                "xl/embeddings/", "xl/macrosheets/",
                                                "xl/model/"))
                        or n.casefold() == "xl/connections.xml" for n in members),
                "External/embedded refresh or macro-sheet resources refused")
    book = load_workbook(BytesIO(data), read_only=True, data_only=False,
                         keep_vba=False, keep_links=False)
    try:
        require(REQUIRED | {MARKER_SHEET} <= set(book.sheetnames), "Incomplete demo surface")
        marker = book[MARKER_SHEET]
        require(marker["A1"].value == "DIOMIL_FICTIONAL_OPEN_DAY_V1"
                and marker["B1"].value == "NO_CLINICAL_SOURCE", "Fictional marker required")
        require(all(book[name].sheet_state == "visible"
                    for name in ("MASTER_SCHEDULE", "THERAPIST_DAILY", "DAILY_INPUT")),
                "Demo surface hidden")
    finally:
        book.close()


def prepare(previews, output):
    evidence = _Evidence(previews)
    require(output.parent.resolve() == evidence.root and not output.exists()
            and output.name.startswith("DIOMIL_SYNTHETIC_VISUAL_REVIEW_"),
            "Fresh visual-review directory required")
    # Check every source before creating any output.
    sources = []
    for name, locator in INVENTORY:
        data = evidence.read(locator)
        validate_snapshot(data)
        sources.append((name, data))
    evidence.unchanged()
    output.mkdir()
    copies = {}
    for name, data in sources:
        path = output / name
        with path.open("xb") as stream:
            stream.write(data)
        digest = sha256(data).hexdigest()
        require(sha256(path.read_bytes()).hexdigest() == digest, "Copy differs")
        copies[path] = digest
    with (output / "READ_ME.txt").open("x", encoding="utf-8") as stream:
        stream.write(README)
        stream.write("\nSHA256 of copied snapshots:\n")
        for path, digest in copies.items():
            stream.write(f"{digest}  {path.name}\n")
    evidence.unchanged()
    return evidence, copies


def view(copies):
    """Separate Excel instance; only exact temporary copies ever opened."""
    import win32com.client
    excel = win32com.client.DispatchEx("Excel.Application")
    books = []
    try:
        excel.AutomationSecurity = 3  # ForceDisable
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        require(int(excel.AutomationSecurity) == 3 and not bool(excel.EnableEvents),
                "Cannot establish macro-disabled viewing session")
        for path, digest in copies.items():
            require(sha256(path.read_bytes()).hexdigest() == digest, "Review copy changed")
            book = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True,
                                        AddToMru=False, IgnoreReadOnlyRecommended=True)
            books.append(book)
            require(bool(book.ReadOnly), "Read-only Excel open failed")
            book.Activate()
            book.Worksheets("MASTER_SCHEDULE").Activate()
            excel.ActiveWindow.DisplayWorkbookTabs = True
        excel.Visible = True
        excel.DisplayAlerts = True
        print("VISUAL_REVIEW_WINDOWS_OPEN=4", flush=True)
        print("Use View > Switch Windows, and sheet tabs. Do not edit or enable macros.", flush=True)
        input("Press Enter HERE when finished to close the review windows without saving: ")
    finally:
        for book in reversed(books):
            try:
                book.Close(SaveChanges=False)
            except Exception:
                pass  # The user may already have closed this isolated window.
        try:
            excel.Quit()
        except Exception:
            pass


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", action="store_true", required=True)
    parser.add_argument("--open-excel", action="store_true")
    args = parser.parse_args()
    previews = ROOT / "Excel" / "previews"
    output = previews / ("DIOMIL_SYNTHETIC_VISUAL_REVIEW_" + uuid4().hex[:12])
    try:
        evidence, copies = prepare(previews, output)
        print("FOUR_ACCEPTED_ARTIFACT_COPIES_BYTE_EXACT=GREEN")
        print("OUTPUT_DIR=" + str(output), flush=True)
        try:
            if args.open_excel:
                view(copies)
        finally:
            evidence.unchanged()
            require(all(sha256(path.read_bytes()).hexdigest() == digest
                        for path, digest in copies.items()), "Review copy was modified")
        print("ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES")
        print("VISUAL_REVIEW_PACKAGE=GREEN")
        return 0
    except Exception:
        traceback.print_exc()
        print("VISUAL_REVIEW_PACKAGE=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
