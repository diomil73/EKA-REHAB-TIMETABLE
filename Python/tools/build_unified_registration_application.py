from __future__ import annotations

"""Compose the existing registration menu and patient-scheduling engines.

This creates a NEW private/disposable XLSM copy. It never edits the source and
never enables grouped programme Save, Apply/Restore, or role authentication.
"""

import argparse
from dataclasses import dataclass
import hashlib
from pathlib import Path
import sys
import tempfile
from zipfile import BadZipFile, ZipFile

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.registration_menu_vba import (  # noqa: E402
    RegistrationMenuVbaError,
    create_registration_menu_preview,
)
from rehab_excel.patient_registration_scheduling_slice import (  # noqa: E402
    PatientRegistrationBridgeVbaError,
    create_patient_registration_bridge_preview,
)
from tools.build_patient_scheduling_slice_preview import (  # noqa: E402
    _refresh_application_shell,
)


class UnifiedApplicationPreviewError(RuntimeError):
    """Raised when the composed disposable application cannot be built safely."""


@dataclass(frozen=True)
class UnifiedApplicationPreviewReport:
    source_name: str
    output_name: str
    output_sha256: str
    source_unchanged: bool
    vba_present: bool
    registration_menu_installed: bool
    patient_bridge_wired: bool
    patient_scheduling_installed: bool
    therapist_form_installed: bool
    student_form_installed: bool
    application_shell_installed: bool


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _has_symlink_component(path: Path) -> bool:
    current = path.absolute()
    for candidate in (current, *current.parents):
        if candidate.is_symlink():
            return True
    return False


def _is_within(path: Path, parent: Path) -> bool:
    try:
        path.relative_to(parent)
        return True
    except ValueError:
        return False


def _validate_paths(
    source_path: str | Path,
    output_path: str | Path,
    *,
    confirm_disposable_only: bool,
    confirm_source_privacy_reviewed: bool,
) -> tuple[Path, Path]:
    if not confirm_disposable_only:
        raise UnifiedApplicationPreviewError("confirm_disposable_only_required")
    if not confirm_source_privacy_reviewed:
        raise UnifiedApplicationPreviewError("source_privacy_review_confirmation_required")

    source_input = Path(source_path).expanduser()
    output_input = Path(output_path).expanduser()
    if _has_symlink_component(source_input) or _has_symlink_component(output_input):
        raise UnifiedApplicationPreviewError("symlink_path_refused")

    try:
        source = source_input.resolve(strict=True)
        output = output_input.resolve()
    except OSError:
        raise UnifiedApplicationPreviewError("path_resolution_failed") from None

    if not source.is_file():
        raise UnifiedApplicationPreviewError("source_not_a_file")
    if source.suffix.casefold() != ".xlsm" or output.suffix.casefold() != ".xlsm":
        raise UnifiedApplicationPreviewError("xlsm_paths_required")
    if source == output:
        raise UnifiedApplicationPreviewError("source_and_output_must_differ")
    if output.exists():
        raise UnifiedApplicationPreviewError("output_must_be_new")
    repo_root = REPO_ROOT.resolve()
    if _is_within(source, repo_root) or _is_within(output, repo_root):
        raise UnifiedApplicationPreviewError("private_workbooks_must_stay_outside_repository")
    return source, output


def build_unified_application_preview(
    source_path: str | Path,
    output_path: str | Path,
    *,
    confirm_disposable_only: bool = False,
    confirm_source_privacy_reviewed: bool = False,
) -> UnifiedApplicationPreviewReport:
    """Install the existing central menu plus the wired patient/scheduling slice.

    Composition order:
      1. Registration menu, therapist form, student form, application shell,
         MASTER navigation and DAILY_INPUT actions.
      2. Replace the preview-only patient form with the existing in-session
         patient registration bridge, then install the existing patient
         scheduling/edit forms, MASTER renderer and daily visual refresh.
      3. Re-apply and verify the application shell on the final copy.

    The intermediate workbook is temporary and is deleted automatically.
    """
    source, output = _validate_paths(
        source_path,
        output_path,
        confirm_disposable_only=confirm_disposable_only,
        confirm_source_privacy_reviewed=confirm_source_privacy_reviewed,
    )
    source_before = _sha256(source)
    output.parent.mkdir(parents=True, exist_ok=True)
    stage = "registration_menu"

    try:
        with tempfile.TemporaryDirectory(prefix="eka-unified-registration-") as temp_dir:
            menu_stage = Path(temp_dir) / "registration-menu-stage.xlsm"
            menu_report = create_registration_menu_preview(
                source,
                menu_stage,
                overwrite=False,
            )
            if not (
                menu_report.vba_present
                and menu_report.module_present
                and menu_report.form_present
                and menu_report.source_unchanged
            ):
                raise UnifiedApplicationPreviewError("registration_menu_verification_failed")

            stage = "patient_registration_and_scheduling"
            patient_report = create_patient_registration_bridge_preview(
                menu_stage,
                output,
                overwrite=False,
            )
            if not (
                patient_report.vba_present
                and patient_report.form_present
                and patient_report.bridge_wired
                and patient_report.source_unchanged
            ):
                raise UnifiedApplicationPreviewError("patient_bridge_verification_failed")

        stage = "application_shell"
        _refresh_application_shell(output)

        stage = "final_package_verification"
        if _sha256(source) != source_before:
            raise UnifiedApplicationPreviewError("source_hash_changed")
        with ZipFile(output) as archive:
            if archive.testzip() is not None:
                raise UnifiedApplicationPreviewError("output_zip_integrity_failed")
            if "xl/vbaProject.bin" not in archive.namelist():
                raise UnifiedApplicationPreviewError("output_vba_project_missing")

        return UnifiedApplicationPreviewReport(
            source_name=source.name,
            output_name=output.name,
            output_sha256=_sha256(output),
            source_unchanged=True,
            vba_present=True,
            registration_menu_installed=True,
            patient_bridge_wired=True,
            patient_scheduling_installed=True,
            therapist_form_installed=True,
            student_form_installed=True,
            application_shell_installed=True,
        )
    except Exception as exc:
        try:
            output.unlink(missing_ok=True)
        except OSError:
            pass
        if isinstance(exc, UnifiedApplicationPreviewError):
            raise
        if isinstance(exc, (RegistrationMenuVbaError, PatientRegistrationBridgeVbaError)):
            raise UnifiedApplicationPreviewError(
                f"stage={stage}; reason={type(exc).__name__}"
            ) from None
        raise UnifiedApplicationPreviewError(
            f"stage={stage}; reason={type(exc).__name__}"
        ) from None


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Build a new disposable XLSM copy combining the existing registration "
            "menu and patient-registration/scheduling engines."
        )
    )
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument(
        "--confirm-disposable-only",
        action="store_true",
        help="Confirm that the source is an approved empty/synthetic disposable workbook.",
    )
    parser.add_argument(
        "--confirm-source-privacy-reviewed",
        action="store_true",
        help="Confirm that the source has passed its separate local privacy review.",
    )
    return parser


def main() -> int:
    args = _build_parser().parse_args()
    try:
        report = build_unified_application_preview(
            args.source,
            args.output,
            confirm_disposable_only=args.confirm_disposable_only,
            confirm_source_privacy_reviewed=args.confirm_source_privacy_reviewed,
        )
    except Exception as exc:
        reason = str(exc) if isinstance(exc, UnifiedApplicationPreviewError) else type(exc).__name__
        print("UNIFIED_REGISTRATION_SCHEDULING=SAFETY_STOP")
        print("REASON=" + reason)
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2

    print("UNIFIED_REGISTRATION_SCHEDULING=CREATED")
    print("SOURCE_UNCHANGED=YES")
    print("REGISTRATION_MENU=INSTALLED")
    print("PATIENT_REGISTRATION_BRIDGE=WIRED")
    print("PATIENT_SCHEDULING_UI=INSTALLED")
    print("THERAPIST_FORM=INSTALLED")
    print("STUDENT_FORM=INSTALLED")
    print("APPLICATION_SHELL=INSTALLED")
    print("GROUPED_PROGRAM_SAVE=REMAINS_BLOCKED")
    print("ROLE_AUTHENTICATION=NOT_INSTALLED")
    print("OPERATIONAL_ACCEPTANCE=NO")
    print("OUTPUT_FILE=" + report.output_name)
    print("OUTPUT_SHA256=" + report.output_sha256)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
