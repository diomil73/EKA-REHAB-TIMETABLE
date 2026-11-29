"""Install and independently read back the patient-program UserForm on a disposable XLSM copy.

This diagnostic never opens the source for writing and never enables macros.
It only installs the form/runtime code on an exclusive byte-exact copy, saves
that copy, closes it, and verifies the saved VBA source and designer controls
after a read-only reopen. It does not invoke the form or write patient data.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import re
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.patient_program_form_vba import (
    PATIENT_PROGRAM_FORM_NAME,
    PATIENT_PROGRAM_MODULE_NAME,
    PATIENT_PROGRAM_FORM_CODE,
    PATIENT_PROGRAM_MODULE_CODE,
    install_patient_program_ui,
)
from rehab_excel.vba_form_designer_audit import audit_userform_designers
from rehab_excel.vba_semantic_audit import FORM_TYPE
from tools.prepare_native_probe_copy import create_probe_copy


class PatientProgramNativeDiagnosticError(RuntimeError):
    """Native disposable-copy installation or readback failed."""


_EXPECTED_CONTROLS = frozenset({
    "lblTitle", "lblPatient", "lblHint", "lblColTreatment", "lblColIncluded",
    "lblColDays", "lblColTime", "lblColProvider", "lstTreatments",
    "cmdValidateGroups", "lblEditing", "lblDays", "cboDayPattern", "lblTime",
    "cboTime", "lblProvider", "cboProvider", "lstGroups", "cmdGroupNew",
    "cmdGroupAdd", "cmdGroupUpdate", "cmdGroupRemove", "lblPreference",
    "lblStatus", "cmdAutoComplete", "cmdSaveProgram", "cmdClose",
})


def _sha256(path: Path) -> str:
    digest = sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _configure_excel(app, *, readonly: bool = False) -> None:
    app.AutomationSecurity = 3
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.ScreenUpdating = False
    app.AskToUpdateLinks = False


def _excel_factory():
    if sys.platform != "win32":
        raise PatientProgramNativeDiagnosticError("Windows + native Excel required")
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        raise PatientProgramNativeDiagnosticError("pywin32 is required") from None
    return win32com.client.DispatchEx("Excel.Application")


def _position_control(control, left: float, top: float) -> None:
    control.Left = left
    control.Top = top


def _component_map(workbook) -> dict[str, object]:
    project = workbook.VBProject
    if int(project.Protection) != 0:
        raise PatientProgramNativeDiagnosticError("VBA project is protected")
    components = project.VBComponents
    result = {}
    for index in range(1, int(components.Count) + 1):
        component = components.Item(index)
        name = str(component.Name)
        key = name.casefold()
        if not name or key in result:
            raise PatientProgramNativeDiagnosticError("VBA component inventory is ambiguous")
        result[key] = component
    return result


def _assert_no_auto_open_macros(workbook) -> None:
    for component in _component_map(workbook).values():
        module = component.CodeModule
        count = int(module.CountOfLines)
        if count <= 0:
            continue
        source = str(module.Lines(1, count))
        if re.search(
            r"(?im)^\s*(?:(?:Public|Private|Friend)\s+)?Sub\s+Auto_Open\s*(?:\\(|$)",
            source,
        ):
            raise PatientProgramNativeDiagnosticError(
                "Refusing native provisioning while Auto_Open exists"
            )


def _module_source(component) -> str:
    module = component.CodeModule
    count = int(module.CountOfLines)
    return str(module.Lines(1, count)) if count else ""


def _control_names(form_component) -> frozenset[str]:
    controls = form_component.Designer.Controls
    count = int(controls.Count)
    names = []
    for index in range(count):
        names.append(str(controls.Item(index).Name))
    folded = [name.casefold() for name in names]
    if len(folded) != len(set(folded)):
        raise PatientProgramNativeDiagnosticError("Duplicate UserForm control names")
    return frozenset(names)


def _form_designer_evidence(workbook):
    names = tuple(
        str(component.Name)
        for component in _component_map(workbook).values()
        if int(component.Type) == FORM_TYPE
    )
    if not names:
        raise PatientProgramNativeDiagnosticError("No UserForms found after provisioning")
    return audit_userform_designers(workbook, expected_form_names=names)


def _canonical_source(component) -> str:
    return _module_source(component).replace("\r\n", "\n").rstrip("\n")


def _assert_other_component_code_unchanged(before, after) -> dict[str, str]:
    ignored = {PATIENT_PROGRAM_FORM_NAME.casefold(), PATIENT_PROGRAM_MODULE_NAME.casefold()}
    common = (set(before) & set(after)) - ignored
    if not common:
        raise PatientProgramNativeDiagnosticError("No pre-existing VBA components to protect")
    preserved = {key: _canonical_source(after[key]) for key in common}
    changed = sum(
        _canonical_source(before[key]) != preserved[key]
        for key in common
    )
    missing = (set(before) - ignored) - set(after)
    added = set(after) - set(before) - ignored
    if changed or missing or added:
        raise PatientProgramNativeDiagnosticError(
            "Unrelated VBA component inventory/source changed during installation"
        )
    return preserved

def _install_and_save(path: Path, *, excel_factory) -> tuple[dict[str, str], int, tuple]:
    app = None
    workbook = None
    try:
        app = excel_factory()
        _configure_excel(app)
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if bool(workbook.ReadOnly) or bool(workbook.VBASigned):
            raise PatientProgramNativeDiagnosticError(
                "Disposable copy is read-only or digitally signed"
            )
        _assert_no_auto_open_macros(workbook)
        before = _component_map(workbook)
        before_forms = tuple(
            str(component.Name)
            for component in before.values()
            if int(component.Type) == FORM_TYPE
        )
        before_designers = (
            audit_userform_designers(workbook, expected_form_names=before_forms)
            if before_forms else ()
        )
        install_patient_program_ui(workbook.VBProject, position_control=_position_control)
        after = _component_map(workbook)
        preserved = _assert_other_component_code_unchanged(before, after)
        after_forms = tuple(
            str(component.Name)
            for component in after.values()
            if int(component.Type) == FORM_TYPE
        )
        after_designers = audit_userform_designers(
            workbook, expected_form_names=after_forms,
        )
        before_by_name = {item.name: item for item in before_designers}
        after_by_name = {item.name: item for item in after_designers}
        for name in set(before_by_name) - {PATIENT_PROGRAM_FORM_NAME.casefold()}:
            if before_by_name[name] != after_by_name.get(name):
                raise PatientProgramNativeDiagnosticError(
                    "Unrelated UserForm designer changed during installation"
                )

        module = after.get(PATIENT_PROGRAM_MODULE_NAME.casefold())
        form = after.get(PATIENT_PROGRAM_FORM_NAME.casefold())
        if module is None or form is None or int(form.Type) != FORM_TYPE:
            raise PatientProgramNativeDiagnosticError("Patient-program VBA components missing")
        if _module_source(module).replace("\r\n", "\n").rstrip("\n") != (
            PATIENT_PROGRAM_MODULE_CODE.replace("\r\n", "\n").rstrip("\n")
        ):
            raise PatientProgramNativeDiagnosticError("Patient-program runtime source mismatch")
        if _module_source(form).replace("\r\n", "\n").rstrip("\n") != (
            PATIENT_PROGRAM_FORM_CODE.replace("\r\n", "\n").rstrip("\n")
        ):
            raise PatientProgramNativeDiagnosticError("Patient-program UserForm source mismatch")
        controls = _control_names(form)
        if controls != _EXPECTED_CONTROLS:
            raise PatientProgramNativeDiagnosticError(
                "Patient-program UserForm control inventory mismatch"
            )

        workbook.Save()
        workbook.Close(SaveChanges=False)
        workbook = None
        app.Quit()
        app = None
        return preserved, len(controls), after_designers
    except PatientProgramNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramNativeDiagnosticError(
            "Native Excel installation failed; see local Excel/VBA diagnostics"
        ) from exc
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass


def _readonly_reopen(path: Path, *, excel_factory, expected_code, expected_designers) -> tuple[int, int]:
    app = None
    workbook = None
    try:
        app = excel_factory()
        _configure_excel(app, readonly=True)
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise PatientProgramNativeDiagnosticError("Final verification was not read-only")
        components = _component_map(workbook)
        observed_code = {
            name: _canonical_source(components[name])
            for name in expected_code
            if name in components
        }
        if observed_code != expected_code:
            raise PatientProgramNativeDiagnosticError(
                "Unrelated VBA source changed after saved workbook reopen"
            )
        module = components.get(PATIENT_PROGRAM_MODULE_NAME.casefold())
        form = components.get(PATIENT_PROGRAM_FORM_NAME.casefold())
        if module is None or form is None or int(form.Type) != FORM_TYPE:
            raise PatientProgramNativeDiagnosticError("Saved patient-program components missing")
        if _module_source(module).replace("\r\n", "\n").rstrip("\n") != (
            PATIENT_PROGRAM_MODULE_CODE.replace("\r\n", "\n").rstrip("\n")
        ):
            raise PatientProgramNativeDiagnosticError("Runtime source changed after reopen")
        if _module_source(form).replace("\r\n", "\n").rstrip("\n") != (
            PATIENT_PROGRAM_FORM_CODE.replace("\r\n", "\n").rstrip("\n")
        ):
            raise PatientProgramNativeDiagnosticError("UserForm source changed after reopen")
        controls = _control_names(form)
        if controls != _EXPECTED_CONTROLS:
            raise PatientProgramNativeDiagnosticError("Saved UserForm control inventory mismatch")
        designers = _form_designer_evidence(workbook)
        if designers != expected_designers:
            raise PatientProgramNativeDiagnosticError(
                "UserForm designer evidence changed after saved workbook reopen"
            )
        target = next(
            (item for item in designers if item.name == PATIENT_PROGRAM_FORM_NAME.casefold()),
            None,
        )
        if target is None or target.controls != len(_EXPECTED_CONTROLS):
            raise PatientProgramNativeDiagnosticError("Saved UserForm designer readback mismatch")
        workbook.Close(SaveChanges=False)
        workbook = None
        app.Quit()
        app = None
        return len(components), target.controls
    except PatientProgramNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramNativeDiagnosticError(
            "Read-only native Excel reopen verification failed"
        ) from exc
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass


def diagnose_patient_program_form(
    source_path: str | Path,
    output_path: str | Path,
    *,
    excel_factory=None,
) -> dict[str, object]:
    source = Path(source_path).resolve()
    output = Path(output_path).resolve()
    if source == output:
        raise PatientProgramNativeDiagnosticError("Source and output must be different files")
    source_hash = _sha256(source) if source.is_file() else ""
    if not source_hash:
        raise PatientProgramNativeDiagnosticError("Source workbook not found")
    copy_result = create_probe_copy(source, output)
    created_output = True
    try:
        selected_factory = excel_factory or _excel_factory
        preserved_code, installed_controls, saved_designers = _install_and_save(
            output, excel_factory=selected_factory,
        )
        components, readback_controls = _readonly_reopen(
            output,
            excel_factory=selected_factory,
            expected_code=preserved_code,
            expected_designers=saved_designers,
        )
        preserved = len(preserved_code)
        if _sha256(source) != source_hash:
            raise PatientProgramNativeDiagnosticError("Source workbook changed during diagnostic")
        return {
            "source_unchanged": True,
            "copy_byte_exact_before_install": bool(copy_result["byte_exact"]),
            "preserved_components": preserved,
            "installed_controls": installed_controls,
            "readback_controls": readback_controls,
            "components_after_reopen": components,
            "output_path": str(output),
        }
    except Exception:
        if created_output:
            output.unlink(missing_ok=True)
        raise


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Install and read back patient-program UserForm on a disposable XLSM copy"
    )
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        result = diagnose_patient_program_form(args.source, args.output)
    except Exception as exc:
        print(f"SAFETY STOP: PATIENT PROGRAM FORM NATIVE DIAGNOSTIC FAILED ({type(exc).__name__})")
        return 2
    print("PATIENT PROGRAM FORM NATIVE INSTALL + READBACK GREEN")
    print(f"Preserved existing VBA components: {result['preserved_components']}")
    print(f"Installed UserForm controls: {result['installed_controls']}")
    print(f"Reopened UserForm controls: {result['readback_controls']}")
    print(f"VBA components after reopen: {result['components_after_reopen']}")
    print("Source workbook unchanged: YES")
    print("Macros enabled during provisioning: NO")
    print("Form instantiated or invoked: NO")
    print("Patient data written: NO")
    print(f"Disposable preview: {result['output_path']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
