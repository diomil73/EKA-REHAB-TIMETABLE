"""Install and read back only the MASTER grouped renderer on a disposable XLSM.

Macros remain disabled. The source workbook and patient data are never written.
This is source-install/readback evidence only, not a rendered-cell or workflow test.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.patient_program_master_render_vba import (
    MASTER_RENDER_MODULE_CODE,
    MASTER_RENDER_MODULE_NAME,
    install_patient_program_master_render_module,
)
from tools.diagnose_patient_program_form_native import (
    _canonical_source,
    _component_map,
    _configure_excel,
    _excel_factory,
    _failure_signature,
    _sha256,
    _source_mismatch_summary,
)
from tools.prepare_native_probe_copy import create_probe_copy



def _vba_code_casefold_preserving_literals_and_comments(source: str) -> str:
    """Normalize VBA code-token casing while preserving strings and comments exactly."""
    normalized = source.replace("\r\n", "\n").replace("\r", "\n")
    output_lines = []
    for line in normalized.split("\n"):
        output = []
        index = 0
        in_string = False
        while index < len(line):
            char = line[index]
            if in_string:
                output.append(char)
                if char == '"':
                    if index + 1 < len(line) and line[index + 1] == '"':
                        output.append('"')
                        index += 2
                        continue
                    in_string = False
                index += 1
                continue
            if char == '"':
                in_string = True
                output.append(char)
                index += 1
                continue
            if char == "'":
                output.append(line[index:])
                break
            # A Rem statement comment is case-insensitive VBA syntax. Preserve
            # its text exactly, just like apostrophe comments.
            previous = line[index - 1] if index else " "
            rem_token = line[index:index + 3]
            following = line[index + 3] if index + 3 < len(line) else ""
            if (
                rem_token.casefold() == "rem"
                and (previous.isspace() or previous == ":")
                and (not following or following.isspace())
            ):
                output.append(line[index:])
                break
            output.append(char.casefold())
            index += 1
        output_lines.append("".join(output))
    return "\n".join(output_lines)


def _vba_source_equal_ignoring_code_case(expected: str, actual: str) -> bool:
    """Allow VBA editor casing of code tokens, never string/comment changes."""
    return (
        _vba_code_casefold_preserving_literals_and_comments(expected)
        == _vba_code_casefold_preserving_literals_and_comments(actual)
    )


class PatientProgramMasterNativeDiagnosticError(RuntimeError):
    """Disposable MASTER renderer installation or readback failed."""


def _install_and_save(path: Path, *, excel_factory):
    app = None
    workbook = None
    stage = "create isolated Excel instance"
    try:
        app = excel_factory()
        stage = "configure Excel with macros and events disabled"
        _configure_excel(app)
        stage = "open disposable copy for MASTER renderer installation"
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if bool(workbook.ReadOnly) or bool(workbook.VBASigned):
            raise PatientProgramMasterNativeDiagnosticError(
                "Disposable copy is read-only or digitally signed"
            )
        if int(workbook.VBProject.Protection) != 0:
            raise PatientProgramMasterNativeDiagnosticError("VBA project is protected")

        stage = "capture pre-install VBA inventory and source"
        before = _component_map(workbook)
        before_other = {
            name: _canonical_source(component)
            for name, component in before.items()
            if name != MASTER_RENDER_MODULE_NAME.casefold()
        }

        stage = "install only the MASTER renderer module"
        install_patient_program_master_render_module(workbook.VBProject)

        stage = "verify no unrelated VBA component changed"
        after = _component_map(workbook)
        after_other = {
            name: _canonical_source(component)
            for name, component in after.items()
            if name != MASTER_RENDER_MODULE_NAME.casefold()
        }
        before_names = set(before_other)
        after_names = set(after_other)
        added_names = sorted(after_names - before_names)
        missing_names = sorted(before_names - after_names)
        common_names = before_names & after_names
        case_only_names = sorted(
            name for name in common_names
            if before_other[name] != after_other[name]
            and _vba_source_equal_ignoring_code_case(before_other[name], after_other[name])
        )
        changed_names = sorted(
            name for name in common_names
            if not _vba_source_equal_ignoring_code_case(before_other[name], after_other[name])
        )
        # String literals and both comment forms remain exact. Only casing in
        # executable VBA code tokens may be normalized by the native editor.
        if added_names or missing_names or changed_names:
            # Report only non-content metadata and Unicode-safe mismatch
            # signatures. Never emit VBA source text or line contents.
            changed_details = [
                f"{name}: casefold_equivalent={before_other[name].casefold() == after_other[name].casefold()}; "
                f"code_case_only={_vba_source_equal_ignoring_code_case(before_other[name], after_other[name])}; "
                f"{_source_mismatch_summary(before_other[name], after_other[name])}"
                for name in changed_names
            ]
            raise PatientProgramMasterNativeDiagnosticError(
                "Unrelated VBA component inventory/source changed; "
                f"added={added_names}; missing={missing_names}; "
                f"source_changed={changed_names}; "
                f"source_drift_details={changed_details}"
            )
        if case_only_names:
            print(
                "UNRELATED VBA CODE CASE NORMALIZATION ACCEPTED; "
                "string literals and comments preserved exactly: "
                f"{case_only_names}"
            )

        stage = "verify exact MASTER renderer source before save"
        module = after.get(MASTER_RENDER_MODULE_NAME.casefold())
        if module is None:
            raise PatientProgramMasterNativeDiagnosticError("MASTER renderer module missing")
        observed_master_source = _canonical_source(module)
        expected_master_source = MASTER_RENDER_MODULE_CODE.rstrip("\\n")
        if not _vba_source_equal_ignoring_code_case(
            expected_master_source, observed_master_source
        ):
            raise PatientProgramMasterNativeDiagnosticError(
                "MASTER renderer VBA source mismatch before save; "
                f"code_case_only=False; "
                f"casefold_equivalent={expected_master_source.casefold() == observed_master_source.casefold()}; "
                f"{_source_mismatch_summary(expected_master_source, observed_master_source)}"
            )
        if observed_master_source != expected_master_source:
            print(
                "MASTER renderer VBA code-case normalization accepted; "
                "string literals and comments preserved exactly"
            )

        stage = "save disposable workbook"
        workbook.Save()
        stage = "close workbook after save"
        workbook.Close(SaveChanges=False)
        workbook = None
        stage = "quit installation Excel instance"
        app.Quit()
        app = None
        return before_other
    except PatientProgramMasterNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramMasterNativeDiagnosticError(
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


def _readonly_reopen(path: Path, *, excel_factory, expected_other):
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
            raise PatientProgramMasterNativeDiagnosticError(
                "Final verification was not read-only"
            )

        stage = "read back VBA component inventory and unrelated source"
        components = _component_map(workbook)
        observed_other = {
            name: _canonical_source(component)
            for name, component in components.items()
            if name != MASTER_RENDER_MODULE_NAME.casefold()
        }
        missing_names = sorted(set(expected_other) - set(observed_other))
        added_names = sorted(set(observed_other) - set(expected_other))
        changed_names = sorted(
            name for name in set(expected_other) & set(observed_other)
            if not _vba_source_equal_ignoring_code_case(
                expected_other[name], observed_other[name]
            )
        )
        if missing_names or added_names or changed_names:
            raise PatientProgramMasterNativeDiagnosticError(
                "Unrelated VBA source changed after saved workbook reopen; "
                f"added={added_names}; missing={missing_names}; "
                f"source_changed={changed_names}"
            )

        stage = "read back exact MASTER renderer source"
        module = components.get(MASTER_RENDER_MODULE_NAME.casefold())
        observed_master_source = _canonical_source(module) if module is not None else ""
        expected_master_source = MASTER_RENDER_MODULE_CODE.rstrip("\\n")
        if module is None or not _vba_source_equal_ignoring_code_case(
            expected_master_source, observed_master_source
        ):
            raise PatientProgramMasterNativeDiagnosticError(
                "MASTER renderer source changed after saved workbook reopen; "
                f"module_missing={module is None}; "
                f"casefold_equivalent={expected_master_source.casefold() == observed_master_source.casefold()}; "
                f"{_source_mismatch_summary(expected_master_source, observed_master_source)}"
            )
        if observed_master_source != expected_master_source:
            print(
                "MASTER renderer VBA code-case normalization accepted after reopen; "
                "string literals and comments preserved exactly"
            )

        workbook.Close(SaveChanges=False)
        workbook = None
        app.Quit()
        app = None
        return len(components)
    except PatientProgramMasterNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramMasterNativeDiagnosticError(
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


def diagnose_patient_program_master_render(
    source_path: str | Path,
    output_path: str | Path,
    *,
    excel_factory=None,
) -> dict[str, object]:
    source = Path(source_path).resolve()
    output = Path(output_path).resolve()
    if source == output:
        raise PatientProgramMasterNativeDiagnosticError(
            "Source and output must be different files"
        )
    source_hash = _sha256(source) if source.is_file() else ""
    if not source_hash:
        raise PatientProgramMasterNativeDiagnosticError("Source workbook not found")

    copy_result = create_probe_copy(source, output)
    try:
        selected_factory = excel_factory or _excel_factory
        expected_other = _install_and_save(output, excel_factory=selected_factory)
        component_count = _readonly_reopen(
            output, excel_factory=selected_factory, expected_other=expected_other,
        )
        if _sha256(source) != source_hash:
            raise PatientProgramMasterNativeDiagnosticError(
                "Source workbook changed during diagnostic"
            )
        return {
            "source_unchanged": True,
            "copy_byte_exact_before_install": bool(copy_result["byte_exact"]),
            "preserved_components": len(expected_other),
            "components_after_reopen": component_count,
            "output_path": str(output),
        }
    except Exception as exc:
        try:
            source_unchanged = _sha256(source) == source_hash
        except Exception:
            source_unchanged = False
        try:
            output_hash = _sha256(output) if output.is_file() else "missing"
        except Exception:
            output_hash = "unavailable"
        suffix = (
            f"; source_unchanged={'YES' if source_unchanged else 'NO'}; "
            f"disposable output preserved: {output}; output_sha256={output_hash}"
        )
        raise PatientProgramMasterNativeDiagnosticError(
            f"{exc}{suffix}"
        ) from None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Install/read back MASTER grouped renderer on a disposable XLSM"
    )
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        result = diagnose_patient_program_master_render(args.source, args.output)
    except Exception as exc:
        print(
            "SAFETY STOP: PATIENT PROGRAM MASTER NATIVE DIAGNOSTIC FAILED "
            f"({type(exc).__name__}): {exc}"
        )
        return 2
    print("PATIENT PROGRAM MASTER RENDERER NATIVE INSTALL + READBACK GREEN")
    print(f"Preserved unrelated VBA components: {result['preserved_components']}")
    print(f"VBA components after reopen: {result['components_after_reopen']}")
    print("Source workbook unchanged: YES")
    print("Macros enabled during provisioning: NO")
    print("Patient data written: NO")
    print("MASTER renderer invoked: NO")
    print(f"Disposable preview: {result['output_path']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
