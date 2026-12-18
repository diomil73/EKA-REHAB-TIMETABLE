"""Operator shell gate cannot continue past failed preflight or erase artifacts."""
from pathlib import Path
import shutil
import subprocess

import pytest


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "Python/tools/run_fictional_native_terminal_gate.ps1"


def test_native_terminal_gate_is_one_script_and_uses_only_tracked_diff_guard():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "function Invoke-DiomilFictionalNativeTerminal" in source
    assert source.strip().endswith("Invoke-DiomilFictionalNativeTerminal")
    assert "$ErrorActionPreference = 'Stop'" in source
    assert "diff --quiet" in source
    assert "diff --cached --quiet" in source
    assert "--untracked" not in source
    assert "status --porcelain" not in source


def test_native_terminal_gate_never_deletes_local_forensic_artifacts():
    source = SCRIPT.read_text(encoding="utf-8").lower()
    for forbidden in (
        "git clean", "reset --hard", "git stash", "remove-item",
        "del ", "rm ", "clear-content", "move-item", "git add",
        "push origin",
    ):
        assert forbidden not in source
    assert 'git -c $repo merge --ff-only "origin/$branch"' in source
    assert "merge --ff-only" in source
    assert "if ($lastexitcode -ne 0)" in source
    assert "--native-terminal" in source
    assert "safety stop: preserve all fictional artifacts" in source


def test_native_terminal_gate_checks_new_exclusive_synthetic_folder():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "DIOMIL_SYNTHETIC_ROLLBACK_" in source
    assert "if (Test-Path -LiteralPath $output)" in source
    assert "FICTIONAL_NATIVE_TERMINAL_EXIT_CODE" in source
    assert "FICTIONAL_NATIVE_TERMINAL_OUTPUT_DIR" in source


def test_native_terminal_gate_powershell_syntax_without_execution():
    pwsh = shutil.which("pwsh")
    if pwsh is None:
        pytest.skip("PowerShell Core parser unavailable on this CI runner")
    path = str(SCRIPT).replace("'", "''")
    parse_only = (
        "$tokens=$null; $errors=$null; "
        "[System.Management.Automation.Language.Parser]::ParseFile("
        "'" + path + "',[ref]$tokens,[ref]$errors)|Out-Null; "
        "if ($errors.Count -ne 0) { exit 2 }"
    )
    result = subprocess.run(
        [pwsh, "-NoProfile", "-NonInteractive", "-Command", parse_only],
        capture_output=True, text=True, timeout=30, check=False,
    )
    assert result.returncode == 0, "PowerShell parse-only safety gate failed"
