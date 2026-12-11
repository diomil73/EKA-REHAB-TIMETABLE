"""Read-only VBA source provenance comparison for private V5 and historical XLSM files.

Reads VBComponent source through native Excel with macros disabled and workbooks
opened read-only. Reports only component names, source hashes, line counts and
cross-workbook exact-match relationships. Never prints or writes VBA source.
No workbook is saved and no macro is invoked.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import re
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
LABEL_RE = re.compile(r"^[A-Z][A-Z0-9_]{0,15}$")


class SafetyStop(Exception):
    """Controlled fail-closed diagnostic stop."""


def canonical_source(source: str) -> str:
    return source.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


def source_digest(source: str) -> str:
    return hashlib.sha256(canonical_source(source).encode("utf-8")).hexdigest()


def summarize_sources(
    inventories: dict[str, dict[str, str]],
) -> list[dict[str, Any]]:
    """Return sanitized source-level relationships; never return source text."""
    if "V5" not in inventories or len(inventories) < 2:
        raise SafetyStop("v5_and_history_required")
    v5 = inventories["V5"]
    rows: list[dict[str, Any]] = []
    for name in sorted(v5):
        digest = v5[name]
        matches = sorted(
            label for label, inventory in inventories.items()
            if label != "V5" and inventory.get(name) == digest
        )
        present = sorted(
            label for label, inventory in inventories.items()
            if label != "V5" and name in inventory
        )
        rows.append({
            "component": name,
            "v5_sha256": digest,
            "historical_present": present,
            "exact_source_matches": matches,
        })
    return rows


def _private_file(path: Path, root: Path) -> Path:
    if path.is_symlink() or not path.is_file() or path.suffix.casefold() != ".xlsm":
        raise SafetyStop("invalid_workbook_path")
    resolved = path.resolve()
    if resolved == REPO_ROOT or REPO_ROOT in resolved.parents:
        raise SafetyStop("repository_workbook_forbidden")
    if root not in resolved.parents:
        raise SafetyStop("workbook_outside_private_root")
    return resolved


def _read_inventory(path: Path, excel: Any) -> dict[str, str]:
    before = hashlib.sha256(path.read_bytes()).hexdigest()
    workbook = None
    try:
        workbook = excel.Workbooks.Open(
            str(path),
            UpdateLinks=0,
            ReadOnly=True,
            AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise SafetyStop("excel_readonly_not_confirmed")
        if not bool(workbook.HasVBProject):
            raise SafetyStop("vba_project_missing")
        components = workbook.VBProject.VBComponents
        inventory: dict[str, str] = {}
        count = int(components.Count)
        if count < 1 or count > 500:
            raise SafetyStop("component_count_out_of_bounds")
        for index in range(1, count + 1):
            component = components.Item(index)
            name = str(component.Name)
            if not name or len(name) > 128 or name in inventory:
                raise SafetyStop("invalid_or_duplicate_component_name")
            module = component.CodeModule
            lines = int(module.CountOfLines)
            if lines < 0 or lines > 100000:
                raise SafetyStop("component_line_count_out_of_bounds")
            source = str(module.Lines(1, lines)) if lines else ""
            inventory[name] = source_digest(source)
        return inventory
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                raise SafetyStop("workbook_close_failed") from None
        after = hashlib.sha256(path.read_bytes()).hexdigest()
        if before != after:
            raise SafetyStop("input_hash_changed")


def inspect(
    v5_path: Path,
    history: list[tuple[str, Path]],
    private_root: Path,
) -> tuple[dict[str, dict[str, str]], list[dict[str, Any]]]:
    if sys.platform != "win32":
        raise SafetyStop("native_windows_excel_required")
    if private_root.is_symlink() or not private_root.is_dir():
        raise SafetyStop("invalid_private_root")
    root = private_root.resolve()
    if root == REPO_ROOT or REPO_ROOT in root.parents:
        raise SafetyStop("repository_private_root_forbidden")
    if not history:
        raise SafetyStop("historical_workbooks_required")
    labels = [label for label, _ in history]
    if len(set(labels)) != len(labels) or any(
        not LABEL_RE.fullmatch(label) or label == "V5" for label in labels
    ):
        raise SafetyStop("invalid_history_labels")
    paths = {"V5": _private_file(v5_path, root)}
    for label, path in history:
        paths[label] = _private_file(path, root)
    if len({str(p).casefold() for p in paths.values()}) != len(paths):
        raise SafetyStop("duplicate_workbook_input")

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        raise SafetyStop("pywin32_unavailable") from None

    excel = None
    inventories: dict[str, dict[str, str]] = {}
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3
        for label, path in paths.items():
            inventories[label] = _read_inventory(path, excel)
    except SafetyStop:
        raise
    except Exception as exc:
        # COM exception messages can contain private paths or workbook content.
        raise SafetyStop(f"excel_readback_{type(exc).__name__}") from None
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                raise SafetyStop("excel_quit_failed") from None

    return inventories, summarize_sources(inventories)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Read-only, source-level VBA comparison of private V5 and S-X workbooks"
    )
    parser.add_argument("--v5", required=True, type=Path)
    parser.add_argument("--private-root", required=True, type=Path)
    parser.add_argument(
        "--history", action="append", default=[], metavar="LABEL=PATH",
        help="Historical XLSM input, e.g. S=C:/private/S.xlsm; repeat for T-X",
    )
    args = parser.parse_args(argv)
    try:
        history: list[tuple[str, Path]] = []
        for item in args.history:
            label, separator, raw_path = item.partition("=")
            if not separator or not raw_path:
                raise SafetyStop("invalid_history_argument")
            history.append((label, Path(raw_path)))
        inventories, rows = inspect(args.v5, history, args.private_root)
    except SafetyStop as exc:
        print("V5_HISTORICAL_VBA_SOURCE_AUDIT=SAFETY_STOP")
        print(f"REASON_CODE={exc.args[0]}")
        print("WORKBOOKS_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        return 2

    print("V5_HISTORICAL_VBA_SOURCE_AUDIT=COMPLETE")
    print("SOURCE_LEVEL_COMPARISON=YES")
    print("WORKBOOKS_SAVED=NO")
    print("MACROS_EXECUTED=NO")
    print(f"WORKBOOK_COUNT={len(inventories)}")
    for label, inventory in inventories.items():
        print(f"COMPONENT_COUNT_{label}={len(inventory)}")
    v5_names = set(inventories["V5"])
    for label, inventory in inventories.items():
        if label == "V5":
            continue
        print(f"ONLY_IN_V5_VS_{label}={len(v5_names - set(inventory))}")
        print(f"ONLY_IN_{label}_VS_V5={len(set(inventory) - v5_names)}")
    for row in rows:
        matches = ",".join(row["exact_source_matches"]) or "NONE"
        present = ",".join(row["historical_present"]) or "NONE"
        print(
            f"COMPONENT={row['component']} "
            f"V5_SHA256={row['v5_sha256']} "
            f"HISTORICAL_PRESENT={present} "
            f"EXACT_SOURCE_MATCHES={matches}"
        )
    exact = sum(bool(row["exact_source_matches"]) for row in rows)
    print(f"V5_COMPONENTS_WITH_EXACT_HISTORICAL_SOURCE_MATCH={exact}")
    print("SOURCE_TEXT_EXPORTED=NO")
    print("CLINICAL_CONTENT_PRINTED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
