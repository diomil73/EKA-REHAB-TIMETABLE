"""Trace a private V5 ledger module against every Git revision of its source template.

The private workbook is opened with native Excel ReadOnly and macros disabled.
Historical source candidates are read from local Git objects; no workbook or
source file is changed. Output contains hashes, commit metadata and similarity
scores only, never VBA source text or clinical content.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import re
import subprocess
import sys
from difflib import SequenceMatcher
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
SOURCE_PATH = "Python/rehab_excel/daily_change_ledger_in_place_vba.py"
MODULE_NAME = "modDailyChangeLedger"
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"


class SafetyStop(Exception):
    pass


def canonical_source(source: str) -> str:
    return source.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


def digest(source: str) -> str:
    return hashlib.sha256(canonical_source(source).encode("utf-8")).hexdigest()


def extract_template_source(python_text: str) -> str:
    match = re.search(r"^VBA_CODE\s*=\s*r'''([\s\S]*?)'''", python_text, re.MULTILINE)
    if not match:
        raise SafetyStop("historical_template_source_not_found")
    return canonical_source(match.group(1))


def parse_git_history(output: str) -> list[tuple[str, str, str]]:
    rows = []
    for line in output.splitlines():
        parts = line.split("|", 2)
        if len(parts) != 3:
            continue
        sha, authored, subject = parts
        if re.fullmatch(r"[0-9a-f]{40}", sha):
            rows.append((sha, authored, subject))
    return rows


def compare_sources(actual: str, candidates: list[tuple[str, str, str, str]]) -> list[dict[str, Any]]:
    actual = canonical_source(actual)
    rows = []
    for sha, authored, subject, candidate in candidates:
        candidate = canonical_source(candidate)
        rows.append({
            "commit": sha,
            "authored": authored,
            "subject": subject,
            "lines": len(candidate.splitlines()),
            "sha256": digest(candidate),
            "exact": digest(candidate) == digest(actual),
            "similarity": SequenceMatcher(None, actual, candidate, autojunk=False).ratio(),
        })
    return sorted(rows, key=lambda row: (row["exact"], row["similarity"]), reverse=True)


def _private_candidate(path: Path, private_root: Path) -> Path:
    if path.is_symlink() or not path.is_file() or path.suffix.casefold() != ".xlsm":
        raise SafetyStop("invalid_private_workbook")
    resolved = path.resolve()
    root = private_root.resolve()
    if root.name != PRIVATE_ROOT_NAME or root not in resolved.parents:
        raise SafetyStop("workbook_outside_DIOMIL_PRIVATE")
    if resolved == REPO_ROOT or REPO_ROOT in resolved.parents:
        raise SafetyStop("repository_workbook_forbidden")
    return resolved


def _git_history() -> list[tuple[str, str, str]]:
    result = subprocess.run(
        ["git", "-C", str(REPO_ROOT), "log", "--all", "--follow",
         "--format=%H|%aI|%s", "--", SOURCE_PATH],
        check=True, capture_output=True, text=True, encoding="utf-8",
    )
    rows = parse_git_history(result.stdout)
    if not rows:
        raise SafetyStop("historical_git_revisions_not_found")
    return rows


def _git_source(sha: str) -> str:
    result = subprocess.run(
        ["git", "-C", str(REPO_ROOT), "show", f"{sha}:{SOURCE_PATH}"],
        check=True, capture_output=True, text=True, encoding="utf-8",
    )
    return extract_template_source(result.stdout)


def _read_v5_source(path: Path) -> tuple[str, int]:
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        raise SafetyStop("pywin32_unavailable") from None
    excel = None
    workbook = None
    before = hashlib.sha256(path.read_bytes()).hexdigest()
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3
        workbook = excel.Workbooks.Open(
            str(path), UpdateLinks=0, ReadOnly=True, AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly) or not bool(workbook.HasVBProject):
            raise SafetyStop("read_only_or_vba_project_check_failed")
        component = workbook.VBProject.VBComponents.Item(MODULE_NAME)
        module = component.CodeModule
        count = int(module.CountOfLines)
        if count < 1 or count > 100000:
            raise SafetyStop("invalid_module_line_count")
        source = canonical_source(str(module.Lines(1, count)))
        return source, count
    except SafetyStop:
        raise
    except Exception as exc:
        raise SafetyStop(f"excel_readback_{type(exc).__name__}") from None
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                raise SafetyStop("workbook_close_failed") from None
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                raise SafetyStop("excel_quit_failed") from None
        after = hashlib.sha256(path.read_bytes()).hexdigest()
        if before != after:
            raise SafetyStop("private_workbook_hash_changed")


def run(workbook: Path, private_root: Path) -> int:
    if sys.platform != "win32":
        raise SafetyStop("native_windows_excel_required")
    candidate = _private_candidate(workbook, private_root)
    history = _git_history()
    candidates = []
    for sha, authored, subject in history:
        candidates.append((sha, authored, subject, _git_source(sha)))
    actual, com_lines = _read_v5_source(candidate)
    rows = compare_sources(actual, candidates)

    print("V5_LEDGER_HISTORICAL_SOURCE_TRACE=COMPLETE")
    print(f"V5_ACTUAL_LINES={len(actual.splitlines())}")
    print(f"V5_ACTUAL_SHA256={digest(actual)}")
    print(f"V5_COM_MODULE_LINES={com_lines}")
    print(f"HISTORICAL_REVISIONS_CHECKED={len(rows)}")
    print(f"EXACT_HISTORICAL_MATCHES={sum(row['exact'] for row in rows)}")
    for row in rows[:8]:
        print(
            f"CANDIDATE_COMMIT={row['commit']} "
            f"AUTHORED={row['authored']} "
            f"LINES={row['lines']} "
            f"SHA256={row['sha256']} "
            f"SIMILARITY={row['similarity']:.4f} "
            f"EXACT={str(row['exact']).upper()} "
            f"SUBJECT={row['subject'][:100]}"
        )
    print("WORKBOOK_SAVED=NO")
    print("MACROS_EXECUTED=NO")
    print("VBA_SOURCE_PRINTED=NO")
    print("CLINICAL_CONTENT_PRINTED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", required=True, type=Path)
    parser.add_argument("--private-root", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        return run(args.workbook, args.private_root)
    except SafetyStop as exc:
        print("V5_LEDGER_HISTORICAL_SOURCE_TRACE=SAFETY_STOP")
        print(f"REASON_CODE={exc.args[0]}")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
