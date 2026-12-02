import sys

import pytest

from tools.diagnose_shared_slot_service_prerequisites import collect_report


def test_non_windows_platform_is_reported_without_probing_host():
    def forbidden():
        raise AssertionError("Windows probes must not run off Windows")

    report = collect_report(
        platform_name="linux",
        admin_probe=forbidden,
        service_probe=forbidden,
    )
    assert report == {
        "status": "UNSUPPORTED_PLATFORM",
        "is_windows": False,
        "elevated_admin_token": None,
        "service_create_access": None,
        "program_data_available": False,
        "service_control_executable_available": False,
        "pywin32_service_module_available": False,
        "read_only": True,
    }


def test_windows_report_contains_only_non_identifying_read_only_facts():
    report = collect_report(
        platform_name="win32",
        environ={"ProgramData": "C:/ProgramData"},
        admin_probe=lambda: True,
        service_probe=lambda: False,
        program_data_probe=lambda value: value == "C:/ProgramData",
        executable_probe=lambda name: "C:/Windows/System32/sc.exe" if name == "sc.exe" else None,
    )
    assert report["status"] == "PREFLIGHT_ONLY"
    assert report["is_windows"] is True
    assert report["elevated_admin_token"] is True
    assert report["service_create_access"] is False
    assert report["program_data_available"] is True
    assert report["service_control_executable_available"] is True
    assert report["read_only"] is True
    assert not any("sid" in key.casefold() or "user" in key.casefold() for key in report)


def test_missing_program_data_and_service_permissions_are_not_overstated():
    report = collect_report(
        platform_name="win32",
        environ={},
        admin_probe=lambda: None,
        service_probe=lambda: None,
        program_data_probe=lambda value: False,
        executable_probe=lambda name: None,
    )
    assert report["elevated_admin_token"] is None
    assert report["service_create_access"] is None
    assert report["program_data_available"] is False
    assert report["service_control_executable_available"] is False
    assert report["status"] == "PREFLIGHT_ONLY"


def test_report_does_not_expose_program_data_path_or_identity():
    report = collect_report(
        platform_name="win32",
        environ={"ProgramData": "C:/Users/Example/PrivatePath"},
        admin_probe=lambda: False,
        service_probe=lambda: False,
        program_data_probe=lambda value: True,
        executable_probe=lambda name: None,
    )
    serialized = str(report)
    assert "PrivatePath" not in serialized
    assert "Example" not in serialized
    assert "SID" not in serialized


@pytest.mark.skipif(sys.platform != "win32", reason="Native service preflight is Windows-only")
def test_native_windows_preflight_uses_read_only_probes():
    from tools.diagnose_shared_slot_service_prerequisites import collect_report

    report = collect_report()
    assert report["status"] == "PREFLIGHT_ONLY"
    assert report["is_windows"] is True
    assert report["read_only"] is True
    assert report["elevated_admin_token"] in (True, False, None)
    assert report["service_create_access"] in (True, False, None)
    assert isinstance(report["program_data_available"], bool)
    assert isinstance(report["service_control_executable_available"], bool)
    assert isinstance(report["pywin32_service_module_available"], bool)
