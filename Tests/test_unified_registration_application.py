from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile

import pytest

from tools import build_unified_registration_application as build


def _write_xlsm(path: Path, marker: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(path, "w") as archive:
        archive.writestr("xl/vbaProject.bin", marker.encode("ascii"))
        archive.writestr("[Content_Types].xml", b"<Types/>")


def test_builder_composes_existing_menu_patient_bridge_and_shell(tmp_path, monkeypatch):
    repo = tmp_path / "repo"
    repo.mkdir()
    monkeypatch.setattr(build, "REPO_ROOT", repo)
    private = tmp_path / "private"
    source = private / "DIOMIL_H10_CLEAN_SHELL_V5.xlsm"
    output = private / "DIOMIL_UNIFIED_REGISTRATION_PREVIEW.xlsm"
    _write_xlsm(source, "source-vba")
    source_before = source.read_bytes()
    calls = []

    def fake_menu(source_path, output_path, *, overwrite=False):
        calls.append(("menu", Path(source_path), Path(output_path), overwrite))
        assert Path(source_path) == source
        assert overwrite is False
        _write_xlsm(Path(output_path), "menu-stage-vba")
        return SimpleNamespace(
            vba_present=True,
            module_present=True,
            form_present=True,
            source_unchanged=True,
        )

    def fake_patient(source_path, output_path, *, overwrite=False):
        calls.append(("patient", Path(source_path), Path(output_path), overwrite))
        assert Path(source_path).name == "registration-menu-stage.xlsm"
        assert Path(source_path).exists()
        assert overwrite is False
        _write_xlsm(Path(output_path), "integrated-patient-vba")
        return SimpleNamespace(
            vba_present=True,
            form_present=True,
            bridge_wired=True,
            source_unchanged=True,
        )

    def fake_shell(path):
        calls.append(("shell", Path(path)))
        assert Path(path) == output
        assert output.exists()

    monkeypatch.setattr(build, "create_registration_menu_preview", fake_menu)
    monkeypatch.setattr(build, "create_patient_registration_bridge_preview", fake_patient)
    monkeypatch.setattr(build, "_refresh_application_shell", fake_shell)

    report = build.build_unified_application_preview(
        source,
        output,
        confirm_disposable_only=True,
        confirm_source_privacy_reviewed=True,
    )

    assert [item[0] for item in calls] == ["menu", "patient", "shell"]
    assert report.source_unchanged is True
    assert report.registration_menu_installed is True
    assert report.patient_bridge_wired is True
    assert report.patient_scheduling_installed is True
    assert report.therapist_form_installed is True
    assert report.student_form_installed is True
    assert report.application_shell_installed is True
    assert source.read_bytes() == source_before
    assert output.exists()
    with ZipFile(output) as archive:
        assert archive.testzip() is None
        assert "xl/vbaProject.bin" in archive.namelist()


@pytest.mark.parametrize(
    ("kwargs", "message"),
    [
        ({"confirm_disposable_only": False, "confirm_source_privacy_reviewed": True},
         "confirm_disposable_only_required"),
        ({"confirm_disposable_only": True, "confirm_source_privacy_reviewed": False},
         "source_privacy_review_confirmation_required"),
    ],
)
def test_builder_requires_both_explicit_safety_confirmations(tmp_path, monkeypatch, kwargs, message):
    repo = tmp_path / "repo"
    repo.mkdir()
    monkeypatch.setattr(build, "REPO_ROOT", repo)
    source = tmp_path / "private" / "source.xlsm"
    output = tmp_path / "private" / "output.xlsm"
    _write_xlsm(source, "source-vba")

    with pytest.raises(build.UnifiedApplicationPreviewError, match=message):
        build.build_unified_application_preview(source, output, **kwargs)

    assert not output.exists()


def test_builder_refuses_source_inside_repository(tmp_path, monkeypatch):
    repo = tmp_path / "repo"
    repo.mkdir()
    source = repo / "private-source.xlsm"
    output = tmp_path / "private" / "output.xlsm"
    _write_xlsm(source, "source-vba")
    monkeypatch.setattr(build, "REPO_ROOT", repo)

    with pytest.raises(
        build.UnifiedApplicationPreviewError,
        match="private_workbooks_must_stay_outside_repository",
    ):
        build.build_unified_application_preview(
            source,
            output,
            confirm_disposable_only=True,
            confirm_source_privacy_reviewed=True,
        )


def test_builder_refuses_existing_output_and_never_overwrites(tmp_path, monkeypatch):
    repo = tmp_path / "repo"
    repo.mkdir()
    monkeypatch.setattr(build, "REPO_ROOT", repo)
    source = tmp_path / "private" / "source.xlsm"
    output = tmp_path / "private" / "output.xlsm"
    _write_xlsm(source, "source-vba")
    _write_xlsm(output, "keep-me")
    before = output.read_bytes()

    with pytest.raises(build.UnifiedApplicationPreviewError, match="output_must_be_new"):
        build.build_unified_application_preview(
            source,
            output,
            confirm_disposable_only=True,
            confirm_source_privacy_reviewed=True,
        )

    assert output.read_bytes() == before


def test_builder_refuses_symlinked_source_or_output_path(tmp_path, monkeypatch):
    repo = tmp_path / "repo"
    repo.mkdir()
    monkeypatch.setattr(build, "REPO_ROOT", repo)
    source = tmp_path / "private" / "source.xlsm"
    link = tmp_path / "private" / "linked-source.xlsm"
    output = tmp_path / "private" / "output.xlsm"
    _write_xlsm(source, "source-vba")
    try:
        link.symlink_to(source)
    except (OSError, NotImplementedError):
        pytest.skip("Symlinks are unavailable on this test platform")

    with pytest.raises(build.UnifiedApplicationPreviewError, match="symlink_path_refused"):
        build.build_unified_application_preview(
            link,
            output,
            confirm_disposable_only=True,
            confirm_source_privacy_reviewed=True,
        )
