from __future__ import annotations

import argparse
import hashlib
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.patient_program_master_render_vba import (
    MASTER_RENDER_MODULE_CODE,
    MASTER_RENDER_MODULE_NAME,
)
from rehab_excel.patient_program_transaction_vba import (
    PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
)


def canonical_source(source: str) -> str:
    return source.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


def compare_source(expected: str, actual: str) -> dict[str, Any]:
    expected_text = canonical_source(expected)
    actual_text = canonical_source(actual)
    expected_bytes = expected_text.encode("utf-8")
    actual_bytes = actual_text.encode("utf-8")
    result: dict[str, Any] = {
        "matches": expected_text == actual_text,
        "expected_sha256": hashlib.sha256(expected_bytes).hexdigest(),
        "actual_sha256": hashlib.sha256(actual_bytes).hexdigest(),
        "expected_lines": expected_text.split("\n") if expected_text else [],
        "actual_lines": actual_text.split("\n") if actual_text else [],
    }
    if result["matches"]:
        return result

    expected_lines = result["expected_lines"]
    actual_lines = result["actual_lines"]
    for line_index in range(max(len(expected_lines), len(actual_lines))):
        expected_line = expected_lines[line_index] if line_index < len(expected_lines) else None
        actual_line = actual_lines[line_index] if line_index < len(actual_lines) else None
        if expected_line == actual_line:
            continue
        result["first_difference_line"] = line_index + 1
        result["expected_line"] = expected_line
        result["actual_line"] = actual_line
        if expected_line is None or actual_line is None:
            result["first_difference_column"] = None
            result["expected_character"] = None
            result["actual_character"] = None
            break
        column = 0
        while (
            column < min(len(expected_line), len(actual_line))
            and expected_line[column] == actual_line[column]
        ):
            column += 1
        result["first_difference_column"] = column + 1
        result["expected_character"] = (
            f"{expected_line[column]!r} U+{ord(expected_line[column]):04X}"
            if column < len(expected_line) else "<END-OF-LINE>"
        )
        result["actual_character"] = (
            f"{actual_line[column]!r} U+{ord(actual_line[column]):04X}"
            if column < len(actual_line) else "<END-OF-LINE>"
        )
        break
    return result


def _component_source(workbook: Any, component_name: str) -> str:
    components = workbook.VBProject.VBComponents
    try:
        component = components.Item(component_name)
    except Exception:
        try:
            component = components(component_name)
        except Exception as exc:
            raise RuntimeError(f"VBA component unavailable: {component_name}: {exc}") from None
    code_module = component.CodeModule
    count = int(code_module.CountOfLines)
    return str(code_module.Lines(1, count)) if count else ""


def _inspect_workbook(path: Path, *, dump_dir: Path | None) -> bool:
    if not path.is_file() or path.suffix.lower() != ".xlsm":
        raise RuntimeError(f"Expected an existing XLSM file: {path}")

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        raise RuntimeError("pywin32 is required for native Excel readback") from None

    app = None
    workbook = None
    try:
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AutomationSecurity = 3
        workbook = app.Workbooks.Open(
            str(path.resolve()),
            UpdateLinks=0,
            ReadOnly=True,
            AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise RuntimeError("Excel did not open the synthetic workbook read-only")

        print(f"WORKBOOK={path.resolve()}")
        print("READ_ONLY=YES")
        print("MACROS_DISABLED=YES")
        all_match = True
        modules = (
            (MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE),
            (PATIENT_PROGRAM_TRANSACTION_MODULE_NAME, PATIENT_PROGRAM_TRANSACTION_MODULE_CODE),
        )
        for module_name, expected in modules:
            actual = _component_source(workbook, module_name)
            comparison = compare_source(expected, actual)
            print(f"MODULE={module_name}")
            print(f"SOURCE_MATCH={'YES' if comparison['matches'] else 'NO'}")
            print(f"EXPECTED_LINES={len(comparison['expected_lines'])}")
            print(f"ACTUAL_LINES={len(comparison['actual_lines'])}")
            print(f"EXPECTED_SHA256={comparison['expected_sha256']}")
            print(f"ACTUAL_SHA256={comparison['actual_sha256']}")
            if not comparison["matches"]:
                all_match = False
                for key in (
                    "first_difference_line",
                    "first_difference_column",
                    "expected_character",
                    "actual_character",
                    "expected_line",
                    "actual_line",
                ):
                    if key in comparison:
                        print(f"{key.upper()}={comparison[key]!r}")
                line = comparison.get("first_difference_line")
                if isinstance(line, int):
                    for context_line in range(max(1, line - 2), line + 3):
                        expected_lines = comparison["expected_lines"]
                        actual_lines = comparison["actual_lines"]
                        expected_value = (
                            expected_lines[context_line - 1]
                            if context_line <= len(expected_lines) else "<NO LINE>"
                        )
                        actual_value = (
                            actual_lines[context_line - 1]
                            if context_line <= len(actual_lines) else "<NO LINE>"
                        )
                        print(f"CONTEXT_LINE_{context_line}_EXPECTED={expected_value!r}")
                        print(f"CONTEXT_LINE_{context_line}_ACTUAL={actual_value!r}")
            if dump_dir is not None:
                dump_path = dump_dir / f"READBACK_{module_name}.txt"
                with dump_path.open("x", encoding="utf-8", newline="\n") as stream:
                    stream.write(actual)
                print(f"READBACK_DUMP={dump_path.resolve()}")
        print("WORKBOOK_MODIFIED=NO")
        print(f"ALL_MODULES_MATCH={'YES' if all_match else 'NO'}")
        return all_match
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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Read-only forensic VBA source comparison for a synthetic XLSM"
    )
    parser.add_argument("--workbook", required=True, type=Path)
    parser.add_argument(
        "--dump-dir",
        type=Path,
        help="Optional existing directory for exclusive creation of extracted VBA text files",
    )
    args = parser.parse_args(argv)
    try:
        if args.dump_dir is not None and not args.dump_dir.is_dir():
            raise RuntimeError("--dump-dir must be an existing directory")
        matches = _inspect_workbook(args.workbook, dump_dir=args.dump_dir)
    except Exception as exc:
        print(f"READBACK_INSPECTION_FAILED={type(exc).__name__}: {exc}")
        print("WORKBOOK_MODIFIED=NO (read-only inspector; no Save call)")
        return 2
    return 0 if matches else 2


if __name__ == "__main__":
    raise SystemExit(main())
