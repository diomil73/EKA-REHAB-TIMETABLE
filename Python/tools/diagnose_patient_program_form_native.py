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
            r"(?im)^\s*(?:(?:Public|Private|Friend)\s+)?Sub\s+Auto_Open\s*(?:\(|$)",
            source,
        ):
            raise PatientProgramNativeDiagnosticError(
                "Refusing native provisioning while Auto_Open exists"
            )


def _module_source(component) -> str:
    module = component.CodeModule
    count = int(module.CountOfLines)
    return str(module.Lines(1, count)) if count else ""


def _source_mismatch_summary(expected: str, actual: str) -> str:
    expected_lines = expected.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    actual_lines = actual.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    line_index = next(
        (
            index for index, (left, right) in enumerate(zip(expected_lines, actual_lines), start=1)
            if left != right
        ),
        None,
    )
    if line_index is None and len(expected_lines) != len(actual_lines):
        line_index = min(len(expected_lines), len(actual_lines)) + 1
    expected_line = expected_lines[line_index - 1] if line_index and line_index <= len(expected_lines) else ""
    actual_line = actual_lines[line_index - 1] if line_index and line_index <= len(actual_lines) else ""
    char_index = next(
        (
            index for index, (left, right) in enumerate(zip(expected_line, actual_line), start=1)
            if left != right
        ),
        None,
    )
    if char_index is None and len(expected_line) != len(actual_line):
        char_index = min(len(expected_line), len(actual_line)) + 1
    expected_code = (
        f"U+{ord(expected_line[char_index - 1]):04X}"
        if char_index and char_index <= len(expected_line) else "NONE"
    )
    actual_code = (
        f"U+{ord(actual_line[char_index - 1]):04X}"
        if char_index and char_index <= len(actual_line) else "NONE"
    )
    return (
        f"expected_lines={len(expected_lines)}; actual_lines={len(actual_lines)}; "
        f"first_difference_line={line_index or 'NONE'}; "
        f"expected_line_length={len(expected_line)}; actual_line_length={len(actual_line)}; "
        f"first_difference_column={char_index or 'NONE'}; "
        f"expected_character={expected_code}; actual_character={actual_code}; "
        f"expected_sha256={sha256(expected.encode('utf-8')).hexdigest()}; "
        f"actual_sha256={sha256(actual.encode('utf-8')).hexdigest()}"
    )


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

def _failure_signature(exc: Exception) -> str:
    """Return numeric COM failure identifiers only; never log private workbook text."""
    parts = [f"exception_type={type(exc).__name__}"]
    hresult = getattr(exc, "hresult", None)
    if type(hresult) is int:
        parts.append(f"HRESULT=0x{hresult & 0xffffffff:08X}")
    details = getattr(exc, "excepinfo", None)
    if type(details) in (tuple, list) and len(details) >= 6:
        scode = details[5]
        if type(scode) is int:
            parts.append(f"SCODE=0x{scode & 0xffffffff:08X}")
    return "; ".join(parts)


def _install_and_save(path: Path, *, excel_factory) -> tuple[dict[str, str], int, tuple]:
    app = None
    workbook = None
    stage = "create isolated Excel instance"
    try:
        app = excel_factory()
        stage = "configure Excel with macros and events disabled"
        _configure_excel(app)
        stage = "open disposable copy for installation"
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        stage = "check disposable copy writeability and signature"
        if bool(workbook.ReadOnly) or bool(workbook.VBASigned):
            raise PatientProgramNativeDiagnosticError(
                "Disposable copy is read-only or digitally signed"
            )
        stage = "check for Auto_Open procedures"
        _assert_no_auto_open_macros(workbook)
        stage = "capture pre-install VBA component inventory"
        before = _component_map(workbook)
        before_forms = tuple(
            str(component.Name)
            for component in before.values()
            if int(component.Type) == FORM_TYPE
        )
        stage = "audit pre-install UserForm designers"
        before_designers = (
            audit_userform_designers(workbook, expected_form_names=before_forms)
            if before_forms else ()
        )
        stage = "install patient-program runtime and UserForm"
        install_patient_program_ui(workbook.VBProject, position_control=_position_control)
        stage = "verify VBA component inventory and unrelated code"
        after = _component_map(workbook)
        preserved = _assert_other_component_code_unchanged(before, after)
        after_forms = tuple(
            str(component.Name)
            for component in after.values()
            if int(component.Type) == FORM_TYPE
        )
        stage = "audit post-install UserForm designers"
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

        stage = "verify installed runtime and UserForm source"
        module = after.get(PATIENT_PROGRAM_MODULE_NAME.casefold())
        form = after.get(PATIENT_PROGRAM_FORM_NAME.casefold())
        if module is None or form is None or int(form.Type) != FORM_TYPE:
            raise PatientProgramNativeDiagnosticError("Patient-program VBA components missing")
        actual_runtime = _module_source(module).replace("\r\n", "\n").rstrip("\n")
        expected_runtime = PATIENT_PROGRAM_MODULE_CODE.replace("\r\n", "\n").rstrip("\n")
        if actual_runtime != expected_runtime:
            raise PatientProgramNativeDiagnosticError(
                "Patient-program runtime source mismatch; "
                + _source_mismatch_summary(expected_runtime, actual_runtime)
            )
        actual_form = _module_source(form).replace("\r\n", "\n").rstrip("\n")
        expected_form = PATIENT_PROGRAM_FORM_CODE.replace("\r\n", "\n").rstrip("\n")
        if actual_form != expected_form:
            raise PatientProgramNativeDiagnosticError(
                "Patient-program UserForm source mismatch; "
                + _source_mismatch_summary(expected_form, actual_form)
            )
        controls = _control_names(form)
        if controls != _EXPECTED_CONTROLS:
            raise PatientProgramNativeDiagnosticError(
                "Patient-program UserForm control inventory mismatch"
            )

        stage = "save disposable copy"
        workbook.Save()
        stage = "close workbook after save"
        workbook.Close(SaveChanges=False)
        workbook = None
        stage = "quit installation Excel instance"
        app.Quit()
        app = None
        return preserved, len(controls), after_designers
    except PatientProgramNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramNativeDiagnosticError(
            f"Native Excel installation failed at stage: {stage}; {_failure_signature(exc)}"
        ) from None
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
    stage = "create isolated verification Excel instance"
    try:
        app = excel_factory()
        stage = "configure verification Excel with macros disabled"
        _configure_excel(app, readonly=True)
        stage = "reopen saved disposable copy read-only"
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise PatientProgramNativeDiagnosticError("Final verification was not read-only")
        stage = "read back VBA component inventory and unrelated source"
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
        stage = "read back patient-program runtime and UserForm source"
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
        stage = "read back all UserForm designer properties"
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
        stage = "close read-only verification workbook"
        workbook.Close(SaveChanges=False)
        workbook = None
        stage = "quit read-only verification Excel instance"
        app.Quit()
        app = None
        return len(components), target.controls
    except PatientProgramNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramNativeDiagnosticError(
            f"Read-only Excel verification failed at stage: {stage}; {_failure_signature(exc)}"
        ) from None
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
        print(f"SAFETY STOP: PATIENT PROGRAM FORM NATIVE DIAGNOSTIC FAILED ({type(exc).__name__}): {exc}")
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
