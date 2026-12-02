"""Read-only Windows service deployment preflight for DIOMIL.

This diagnostic does not install, start, stop, configure or modify services.
It does not inspect Excel workbooks, patient data, user names or SIDs.
"""
from __future__ import annotations

import ctypes
import importlib.util
import json
import os
from pathlib import Path
import shutil
import sys
from typing import Callable, Mapping


def _elevated_admin_probe() -> bool | None:
    if sys.platform != "win32":
        return None
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return None


def _service_create_access_probe() -> bool | None:
    if sys.platform != "win32":
        return None
    try:
        advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
        open_scm = advapi32.OpenSCManagerW
        open_scm.argtypes = (ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_uint32)
        open_scm.restype = ctypes.c_void_p
        close_handle = advapi32.CloseServiceHandle
        close_handle.argtypes = (ctypes.c_void_p,)
        close_handle.restype = ctypes.c_int
        # SC_MANAGER_CREATE_SERVICE requests a handle only; no service is created.
        handle = open_scm(None, None, 0x0002)
        if not handle:
            return False
        try:
            return True
        finally:
            close_handle(handle)
    except Exception:
        return None


def collect_report(
    *,
    platform_name: str | None = None,
    environ: Mapping[str, str] | None = None,
    admin_probe: Callable[[], bool | None] | None = None,
    service_probe: Callable[[], bool | None] | None = None,
    program_data_probe: Callable[[str], bool] | None = None,
    executable_probe: Callable[[str], str | None] | None = None,
) -> dict[str, object]:
    """Collect non-identifying, read-only service deployment facts."""
    current_platform = sys.platform if platform_name is None else platform_name
    environment = os.environ if environ is None else environ
    if current_platform != "win32":
        return {
            "status": "UNSUPPORTED_PLATFORM",
            "is_windows": False,
            "elevated_admin_token": None,
            "service_create_access": None,
            "program_data_available": False,
            "service_control_executable_available": False,
            "pywin32_service_module_available": False,
            "read_only": True,
        }

    program_data = str(environment.get("ProgramData", "")).strip()
    if program_data_probe is None:
        program_data_probe = lambda value: bool(value) and Path(value).is_dir()
    if executable_probe is None:
        executable_probe = shutil.which
    if admin_probe is None:
        admin_probe = _elevated_admin_probe
    if service_probe is None:
        service_probe = _service_create_access_probe

    try:
        pywin32_available = importlib.util.find_spec("win32service") is not None
    except (ImportError, ValueError):
        pywin32_available = False

    report = {
        "status": "PREFLIGHT_ONLY",
        "is_windows": True,
        "elevated_admin_token": admin_probe(),
        "service_create_access": service_probe(),
        "program_data_available": bool(program_data_probe(program_data)),
        "service_control_executable_available": bool(
            executable_probe("sc.exe") or executable_probe("sc")
        ),
        "pywin32_service_module_available": pywin32_available,
        "read_only": True,
    }
    return report


def main() -> int:
    report = collect_report()
    print(json.dumps(report, ensure_ascii=False, sort_keys=True, indent=2))
    return 0 if report["is_windows"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
