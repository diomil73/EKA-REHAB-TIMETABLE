"""Metadata-only private DIOMIL XLSM inventory; never opens an Office document.

The tool reads file-system metadata and hashes XLSM bytes only. It does not
parse ZIP/XML, inspect workbook cells, read VBA, or launch Excel. It can also
search the current user's PowerShell history for a prior --shell argument and
prints only the basename, never the command or directory path.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import re
from datetime import datetime


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def inventory(roots: list[tuple[str, Path]]) -> list[dict[str, object]]:
    found: dict[str, dict[str, object]] = {}
    for label, root in roots:
        if not root.exists() or not root.is_dir():
            continue
        for path in root.rglob("*"):
            try:
                if path.is_symlink() or not path.is_file() or path.suffix.casefold() != ".xlsm":
                    continue
                resolved = str(path.resolve()).casefold()
                if resolved in found:
                    continue
                stat = path.stat()
                relative = path.relative_to(root)
                found[resolved] = {
                    "root": label,
                    "relative": str(relative),
                    "name": path.name,
                    "size": stat.st_size,
                    "mtime": datetime.fromtimestamp(stat.st_mtime).astimezone().isoformat(timespec="seconds"),
                    "sha256": sha256_file(path),
                }
            except (OSError, PermissionError):
                continue
    return sorted(found.values(), key=lambda row: (str(row["root"]), str(row["relative"]).casefold()))


def shell_history_basename(history: Path) -> str | None:
    if not history.is_file():
        return None
    try:
        text = history.read_text(encoding="utf-8-sig", errors="replace")
    except OSError:
        return None
    matches = re.findall(r"--shell\s+(?:\"([^\"]+)\"|'([^']+)'|(\S+))", text, flags=re.IGNORECASE)
    if not matches:
        return None
    candidate = next((part for part in reversed(matches[-1]) if part), "")
    return candidate.rstrip("`'").replace(chr(92), "/").rsplit("/", 1)[-1] or None


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--private-root", type=Path, required=True)
    parser.add_argument("--preview-root", type=Path, required=True)
    parser.add_argument("--history", type=Path)
    args = parser.parse_args()
    roots = [("PRIVATE_DIOMIL", args.private_root), ("REPOSITORY_PREVIEWS", args.preview_root)]
    rows = inventory(roots)
    print("DIOMIL_XLSM_METADATA_INVENTORY=COMPLETE")
    print("WORKBOOKS_OPENED=NO")
    print("EXCEL_LAUNCHED=NO")
    print("WORKSHEETS_OR_CELLS_READ=NO")
    print("VBA_READ=NO")
    print("FILES_MODIFIED=NO")
    print("XLSM_COUNT=" + str(len(rows)))
    for index, row in enumerate(rows, 1):
        print(f"ITEM_{index}_ROOT={row['root']}")
        print(f"ITEM_{index}_RELATIVE_PATH={row['relative']}")
        print(f"ITEM_{index}_SIZE={row['size']}")
        print(f"ITEM_{index}_MTIME={row['mtime']}")
        print(f"ITEM_{index}_SHA256={row['sha256']}")
    if args.history:
        print("POWERSHELL_HISTORY_SHELL_BASENAME=" + (shell_history_basename(args.history) or "NOT_FOUND"))
    else:
        print("POWERSHELL_HISTORY_SHELL_BASENAME=NOT_CHECKED")
    print("KNOWN_V5_SOURCE_SHA256=444D99C7D3F1ECF785C61EAD3A3E468905853D152BB392E9C93FDBCAB24888FE")
    print("KNOWN_V5_CANDIDATE_SHA256=dbe6faafc87548502afa58a0d095b419f7a209f3c1e69e75d66ed04921eef958")
    print("PRIVACY_ACCEPTANCE=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
