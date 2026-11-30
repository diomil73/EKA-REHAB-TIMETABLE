"""Install and read back the isolated grouped-transaction VBA module on a disposable XLSM.

This diagnostic does not invoke the transaction or write worksheet data.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.patient_program_transaction_vba import (
    PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
    install_patient_program_transaction_module,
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
from tools.diagnose_patient_program_master_render_native import (
    _vba_source_equal_ignoring_code_case,
)
from tools.prepare_native_probe_copy import create_probe_copy


class PatientProgramTransactionNativeDiagnosticError(RuntimeError):
    """Disposable grouped-transaction module installation/readback failed."""


def _component_delta(before: dict[str, str], after: dict[str, str]) -> str:
    before_names = set(before)
    after_names = set(after)
    added = sorted(after_names - before_names)
    missing = sorted(before_names - after_names)
    changed = sorted(
        name for name in before_names & after_names
        if not _vba_source_equal_ignoring_code_case(before[name], after[name])
    )
    return f"added={added}; missing={missing}; source_changed={changed}"


def _install_and_save(path: Path, *, excel_factory):
    app = None
    workbook = None
    stage = "create isolated Excel instance"
    try:
        app = excel_factory()
        stage = "configure Excel with macros and events disabled"
        _configure_excel(app)
        stage = "open disposable copy for transaction-module installation"
        workbook = app.Workbooks.Open(
            str(path.resolve()), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if bool(workbook.ReadOnly) or bool(workbook.VBASigned):
            raise PatientProgramTransactionNativeDiagnosticError(
                "Disposable copy is read-only or digitally signed"
            )
        if int(workbook.VBProject.Protection) != 0:
            raise PatientProgramTransactionNativeDiagnosticError("VBA project is protected")

        stage = "capture unrelated VBA component inventory and source"
        before = _component_map(workbook)
        before_other = {
            name: _canonical_source(component)
            for name, component in before.items()
            if name != PATIENT_PROGRAM_TRANSACTION_MODULE_NAME.casefold()
        }

        stage = "install only PatientProgramTransaction standard module"
        install_patient_program_transaction_module(workbook.VBProject)

        stage = "verify unrelated VBA components remain unchanged"
        after = _component_map(workbook)
        after_other = {
            name: _canonical_source(component)
            for name, component in after.items()
            if name != PATIENT_PROGRAM_TRANSACTION_MODULE_NAME.casefold()
        }
        before_names = set(before_other)
        after_names = set(after_other)
        case_only_names = sorted(
            name for name in before_names & after_names
            if before_other[name] != after_other[name]
            and _vba_source_equal_ignoring_code_case(before_other[name], after_other[name])
        )
        changed_names = sorted(
            name for name in before_names & after_names
            if not _vba_source_equal_ignoring_code_case(before_other[name], after_other[name])
        )
        added_names = sorted(after_names - before_names)
        missing_names = sorted(before_names - after_names)
        if added_names or missing_names or changed_names:
            changed_details = [
                f"{name}: {_source_mismatch_summary(before_other[name], after_other[name])}"
                for name in changed_names
            ]
            raise PatientProgramTransactionNativeDiagnosticError(
                "Unrelated VBA component inventory/source changed; "
                f"added={added_names}; missing={missing_names}; "
                f"source_changed={changed_names}; source_drift_details={changed_details}"
            )
        if case_only_names:
            print(
                "UNRELATED VBA CODE CASE NORMALIZATION ACCEPTED; "
                "string literals and comments preserved exactly: "
                f"{case_only_names}"
            )

        stage = "verify transaction-module source before save"
        module = after.get(PATIENT_PROGRAM_TRANSACTION_MODULE_NAME.casefold())
        observed_transaction_source = _canonical_source(module) if module is not None else ""
        expected_transaction_source = PATIENT_PROGRAM_TRANSACTION_MODULE_CODE.rstrip("\n")
        if module is None or not _vba_source_equal_ignoring_code_case(
            expected_transaction_source, observed_transaction_source
        ):
            raise PatientProgramTransactionNativeDiagnosticError(
                "PatientProgramTransaction source mismatch before save; "
                f"casefold_equivalent={expected_transaction_source.casefold() == observed_transaction_source.casefold()}; "
                f"{_source_mismatch_summary(expected_transaction_source, observed_transaction_source)}"
            )
        if observed_transaction_source != expected_transaction_source:
            print(
                "PatientProgramTransaction VBA code-case normalization accepted; "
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
    except PatientProgramTransactionNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramTransactionNativeDiagnosticError(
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
            raise PatientProgramTransactionNativeDiagnosticError(
                "Final verification was not read-only"
            )

        stage = "read back unrelated VBA component inventory and source"
        components = _component_map(workbook)
        observed_other = {
            name: _canonical_source(component)
            for name, component in components.items()
            if name != PATIENT_PROGRAM_TRANSACTION_MODULE_NAME.casefold()
        }
        expected_names = set(expected_other)
        observed_names = set(observed_other)
        case_only_names = sorted(
            name for name in expected_names & observed_names
            if expected_other[name] != observed_other[name]
            and _vba_source_equal_ignoring_code_case(expected_other[name], observed_other[name])
        )
        changed_names = sorted(
            name for name in expected_names & observed_names
            if not _vba_source_equal_ignoring_code_case(expected_other[name], observed_other[name])
        )
        added_names = sorted(observed_names - expected_names)
        missing_names = sorted(expected_names - observed_names)
        if added_names or missing_names or changed_names:
            changed_details = [
                f"{name}: {_source_mismatch_summary(expected_other[name], observed_other[name])}"
                for name in changed_names
            ]
            raise PatientProgramTransactionNativeDiagnosticError(
                "Unrelated VBA source changed after saved workbook reopen; "
                f"added={added_names}; missing={missing_names}; "
                f"source_changed={changed_names}; source_drift_details={changed_details}"
            )
        if case_only_names:
            print(
                "Unrelated VBA code-case normalization accepted after reopen; "
                "string literals and comments preserved exactly: "
                f"{case_only_names}"
            )

        stage = "read back transaction-module source"
        module = components.get(PATIENT_PROGRAM_TRANSACTION_MODULE_NAME.casefold())
        observed_transaction_source = _canonical_source(module) if module is not None else ""
        expected_transaction_source = PATIENT_PROGRAM_TRANSACTION_MODULE_CODE.rstrip("\n")
        if module is None or not _vba_source_equal_ignoring_code_case(
            expected_transaction_source, observed_transaction_source
        ):
            raise PatientProgramTransactionNativeDiagnosticError(
                "PatientProgramTransaction source changed after saved workbook reopen; "
                f"module_missing={module is None}; "
                f"casefold_equivalent={expected_transaction_source.casefold() == observed_transaction_source.casefold()}; "
                f"{_source_mismatch_summary(expected_transaction_source, observed_transaction_source)}"
            )
        if observed_transaction_source != expected_transaction_source:
            print(
                "PatientProgramTransaction VBA code-case normalization accepted after reopen; "
                "string literals and comments preserved exactly"
            )

        workbook.Close(SaveChanges=False)
        workbook = None
        app.Quit()
        app = None
        return len(components)
    except PatientProgramTransactionNativeDiagnosticError:
        raise
    except Exception as exc:
        raise PatientProgramTransactionNativeDiagnosticError(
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


def diagnose_patient_program_transaction_native(
    source_path: str | Path,
    output_path: str | Path,
    *,
    excel_factory=None,
) -> dict[str, object]:
    source = Path(source_path).resolve()
    output = Path(output_path).resolve()
    if source == output:
        raise PatientProgramTransactionNativeDiagnosticError(
            "Source and output must be different files"
        )
    source_hash = _sha256(source) if source.is_file() else ""
    if not source_hash:
        raise PatientProgramTransactionNativeDiagnosticError("Source workbook not found")

    copy_result = create_probe_copy(source, output)
    try:
        selected_factory = excel_factory or _excel_factory
        expected_other = _install_and_save(output, excel_factory=selected_factory)
        component_count = _readonly_reopen(
            output, excel_factory=selected_factory, expected_other=expected_other,
        )
        if _sha256(source) != source_hash:
            raise PatientProgramTransactionNativeDiagnosticError(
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
        raise PatientProgramTransactionNativeDiagnosticError(
            f"{exc}{suffix}"
        ) from None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Install/read back native grouped transaction module on a disposable XLSM"
    )
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        result = diagnose_patient_program_transaction_native(args.source, args.output)
    except Exception as exc:
        print(
            "SAFETY STOP: PATIENT PROGRAM TRANSACTION NATIVE DIAGNOSTIC FAILED "
            f"({type(exc).__name__}): {exc}"
        )
        return 2
    print("PATIENT PROGRAM TRANSACTION MODULE NATIVE INSTALL + READBACK GREEN")
    print(f"Preserved unrelated VBA components: {result['preserved_components']}")
    print(f"VBA components after reopen: {result['components_after_reopen']}")
    print("Source workbook unchanged: YES")
    print("Macros enabled during provisioning: NO")
    print("Patient data written: NO")
    print("Grouped transaction invoked: NO")
    print(f"Disposable preview: {result['output_path']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
