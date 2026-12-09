"""Focused contract guard for the agreed DIOMIL patient infectious-status header."""
from pathlib import Path
import ast


def test_clean_native_demo_shell_uses_exact_molysmatikos_header():
    root = Path(__file__).resolve().parents[1]
    path = root / "Python" / "rehab_excel" / "trial_demo_native_seed.py"
    module = ast.parse(path.read_text(encoding="utf-8"))
    fn = next(
        item for item in module.body
        if isinstance(item, ast.FunctionDef)
        and item.name == "assert_clean_native_demo_shell"
    )
    expected = ("PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση")
    comparisons = [node for node in ast.walk(fn) if isinstance(node, ast.Compare)]
    assert any(
        isinstance(comp, ast.Tuple)
        and len(comp.elts) == 5
        and all(isinstance(value, ast.Constant) for value in comp.elts)
        and tuple(value.value for value in comp.elts) == expected
        for comparison in comparisons
        for comp in comparison.comparators
    ), "Preflight must require exactly the approved PATIENTS A:E header"
    assert "Λοιμώδης" not in ast.get_source_segment(path.read_text(encoding="utf-8"), fn)
