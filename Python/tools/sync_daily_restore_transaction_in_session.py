from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_restore_sheet_adapters import (  # noqa: E402
    DailyChangeLedgerRestoreAdapter,
    DailyReplacementFactsRestoreAdapter,
    DailyStatisticsRestoreAdapter,
    MasterScheduleRestoreAdapter,
    TherapistDailyRestoreAdapter,
)
from rehab_excel.daily_restore_transaction import (  # noqa: E402
    RESTORE_SHEET_ORDER,
    RestoreTransactionError,
    execute_restore_transaction,
)
from rehab_excel.master_projection import MasterProjectionRow  # noqa: E402
from rehab_excel.writeback import (  # noqa: E402
    CellPatch,
    TextRunPatch,
    WriteIntent,
    WritePlan,
)


class InSessionRestoreBridgeError(RuntimeError):
    pass


def load_transaction_manifest(path: str | Path) -> dict[str, Any]:
    manifest_path = Path(path).resolve()
    if not manifest_path.is_file():
        raise InSessionRestoreBridgeError(f"Restore transaction manifest not found: {manifest_path}")
    try:
        payload = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        raise InSessionRestoreBridgeError(f"Restore transaction manifest is unreadable: {exc}") from exc
    if not isinstance(payload, dict) or payload.get("manifest_version") != 1:
        raise InSessionRestoreBridgeError("Unsupported Restore transaction manifest version")
    required = ("preview_path", "replacement_ids", "master_projection", "therapist_patches", "ledger_schema")
    missing = [key for key in required if key not in payload]
    if missing:
        raise InSessionRestoreBridgeError(f"Restore transaction manifest is missing fields: {missing!r}")
    if payload["ledger_schema"] != "MODERN_A_L":
        raise InSessionRestoreBridgeError(
            "In-session THERAPIST_DAILY renderer currently requires MODERN_A_L ledger schema"
        )
    return payload


def build_transaction_inputs(
    preview_path: str | Path,
    manifest: dict[str, Any],
) -> tuple[tuple[str, ...], tuple[MasterProjectionRow, ...], WritePlan]:
    preview = Path(preview_path).resolve()
    manifest_preview = Path(str(manifest["preview_path"])).resolve()
    if preview != manifest_preview:
        raise InSessionRestoreBridgeError("Manifest preview path does not match the opened preview workbook")

    replacement_ids = tuple(str(value).strip() for value in manifest["replacement_ids"])
    if not replacement_ids or any(not value for value in replacement_ids):
        raise InSessionRestoreBridgeError("Manifest contains an empty replacement-id set")
    if len(replacement_ids) != len(set(replacement_ids)):
        raise InSessionRestoreBridgeError("Manifest contains duplicate replacement ids")

    try:
        projection = tuple(
            MasterProjectionRow(**item)
            for item in manifest["master_projection"]
        )
        patches = tuple(
            CellPatch(
                sheet=item["sheet"],
                cell=item["cell"],
                value=item.get("value"),
                intent=WriteIntent(item["intent"]),
                strike_through=bool(item.get("strike_through", False)),
                font_role=item.get("font_role"),
                fill_role=item.get("fill_role"),
                border_role=item.get("border_role"),
                wrap_text=item.get("wrap_text"),
                min_font_size=item.get("min_font_size"),
                text_runs=tuple(TextRunPatch(**run) for run in item.get("text_runs", ())),
                source_tag=item.get("source_tag"),
            )
            for item in manifest["therapist_patches"]
        )
    except Exception as exc:
        raise InSessionRestoreBridgeError(f"Restore transaction manifest payload is invalid: {exc}") from exc

    if any(patch.sheet != "THERAPIST_DAILY" for patch in patches):
        raise InSessionRestoreBridgeError("Manifest contains a non-THERAPIST_DAILY patch")
    return replacement_ids, projection, WritePlan(str(preview), patches)


def _path_key(value: str | Path) -> str:
    return str(Path(str(value)).resolve()).casefold()


def validate_excel_instance(application, expected_hwnd: int) -> None:
    try:
        actual_hwnd = int(application.Hwnd)
    except Exception as exc:
        raise InSessionRestoreBridgeError(f"Could not read Excel instance HWND: {exc}") from exc
    if actual_hwnd != int(expected_hwnd):
        raise InSessionRestoreBridgeError(
            f"Attached to the wrong Excel instance: expected HWND {expected_hwnd}, got {actual_hwnd}"
        )


def find_open_workbook(application, path: str | Path):
    wanted = _path_key(path)
    matches = []
    for workbook in application.Workbooks:
        try:
            if _path_key(workbook.FullName) == wanted:
                matches.append(workbook)
        except Exception:
            continue
    if len(matches) != 1:
        raise InSessionRestoreBridgeError(
            f"Expected exactly one already-open workbook for {path}; found {len(matches)}"
        )
    return matches[0]


def build_adapters(preview_workbook, target_workbook, replacement_ids, projection, therapist_plan):
    facts = DailyReplacementFactsRestoreAdapter(
        preview_workbook, target_workbook, replacement_ids
    )
    ledger = DailyChangeLedgerRestoreAdapter(
        preview_workbook, target_workbook, replacement_ids
    )
    therapist = TherapistDailyRestoreAdapter(
        preview_workbook, target_workbook, therapist_plan, ledger
    )
    master = MasterScheduleRestoreAdapter(
        preview_workbook, target_workbook, projection
    )
    statistics = DailyStatisticsRestoreAdapter(
        preview_workbook, target_workbook
    )
    adapters = {
        "DAILY_REPLACEMENT_FACTS": facts,
        "DAILY_CHANGE_LEDGER": ledger,
        "THERAPIST_DAILY": therapist,
        "MASTER_SCHEDULE": master,
        "DAILY_STATISTICS": statistics,
    }
    if tuple(adapters) != RESTORE_SHEET_ORDER:
        raise InSessionRestoreBridgeError("Restore adapter order is not the fixed five-sheet order")
    return adapters


def run_in_session_restore(
    *,
    target_path: str | Path,
    preview_path: str | Path,
    manifest_path: str | Path,
    excel_hwnd: int,
    response_path: str | Path | None = None,
    application=None,
) -> dict[str, Any]:
    manifest = load_transaction_manifest(manifest_path)
    replacement_ids, projection, therapist_plan = build_transaction_inputs(preview_path, manifest)

    if application is None:
        try:
            import win32com.client  # type: ignore[import-not-found]
        except ImportError as exc:
            raise InSessionRestoreBridgeError("pywin32 is required for in-session Restore") from exc

        try:
            application = win32com.client.GetActiveObject("Excel.Application")
        except Exception as exc:
            raise InSessionRestoreBridgeError(
                "Could not attach to the already-running Excel application; no workbook was opened"
            ) from exc

    validate_excel_instance(application, excel_hwnd)
    target_workbook = find_open_workbook(application, target_path)
    preview_workbook = find_open_workbook(application, preview_path)
    if target_workbook is preview_workbook:
        raise InSessionRestoreBridgeError("Preview and target must be distinct open workbooks")
    if bool(target_workbook.ReadOnly):
        raise InSessionRestoreBridgeError("Target workbook is read-only")
    if bool(preview_workbook.ReadOnly) is False:
        raise InSessionRestoreBridgeError("Verified preview must be open read-only")

    adapters = build_adapters(
        preview_workbook,
        target_workbook,
        replacement_ids,
        projection,
        therapist_plan,
    )
    try:
        receipt = execute_restore_transaction(
            adapters,
            save_workbook=lambda: target_workbook.Save(),
        )
    except RestoreTransactionError as exc:
        exc.transaction_started = True
        raise
    except Exception as exc:
        # Preflight/snapshot failures occur before the first business write.
        try:
            setattr(exc, "transaction_started", False)
        except Exception:
            pass
        raise
    if receipt.snapshot_cleanup_errors:
        error = InSessionRestoreBridgeError(
            "Five-sheet commit verified, but temporary snapshot cleanup failed: "
            + "; ".join(receipt.snapshot_cleanup_errors)
        )
        error.transaction_started = True
        error.commit_verified = True
        raise error
    return {
        "ok": True,
        "transaction_started": True,
        "commit_verified": True,
        "committed_sheets": list(receipt.committed_sheets),
        "rollback_verified": receipt.rollback_verified,
        "failed_sheet": receipt.failed_sheet,
        "snapshot_cleanup_errors": list(receipt.snapshot_cleanup_errors),
        "replacement_ids": list(replacement_ids),
    }


def _write_response(path: str | Path | None, payload: dict[str, Any]) -> None:
    if path is None:
        return
    response = Path(path).resolve()
    response.parent.mkdir(parents=True, exist_ok=True)
    response.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8-sig")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Synchronize a verified Restore preview into already-open Excel using five owned adapters."
    )
    parser.add_argument("--target", required=True, type=Path)
    parser.add_argument("--preview", required=True, type=Path)
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--excel-hwnd", required=True, type=int)
    parser.add_argument("--response", type=Path)
    args = parser.parse_args()

    try:
        result = run_in_session_restore(
            target_path=args.target,
            preview_path=args.preview,
            manifest_path=args.manifest,
            excel_hwnd=args.excel_hwnd,
            response_path=args.response,
        )
    except Exception as exc:
        rollback_verified = isinstance(exc, RestoreTransactionError) and "rollback verified" in str(exc).casefold()
        rollback_unverified = isinstance(exc, RestoreTransactionError) and "rollback unverified" in str(exc).casefold()
        result = {
            "ok": False,
            "error": str(exc),
            "transaction_started": bool(getattr(exc, "transaction_started", False)),
            "commit_verified": bool(getattr(exc, "commit_verified", False)),
            "rollback_verified": rollback_verified,
            "rollback_unverified": rollback_unverified,
        }
        _write_response(args.response, result)
        print(f"SAFETY STOP: {exc}")
        return 2

    _write_response(args.response, result)
    print("DAILY_RESTORE_FIVE_ADAPTER_TRANSACTION=GREEN")
    print("COMMITTED_SHEETS=" + ",".join(result["committed_sheets"]))
    print("ROLLBACK_PERFORMED=NO")
    print("TARGET_WORKBOOK_OPENED_BY_BRIDGE=NO")
    print("PREVIEW_WORKBOOK_OPENED_BY_BRIDGE=NO")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
