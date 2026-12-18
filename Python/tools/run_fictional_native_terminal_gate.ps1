# Isolated FICTIONAL native terminal Excel experiment ONLY.
# Single-script invocation ensures a preflight throw stops ALL later steps.
# Never delete, reset, stash or publish untracked local forensic files.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Invoke-DiomilFictionalNativeTerminal {
    $repo = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path
    $branch = 'work/afternoon-medical-scope-20261115'
    if ((git -C $repo branch --show-current) -ne $branch) {
        throw 'SAFETY STOP: Wrong DIOMIL branch'
    }
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Git branch check failed'
    }

    # Diff status 0 means no tracked edits. Ignore untracked forensic inventory;
    # explicitly NEVER clean/reset to force a misleading clean worktree.
    git -C $repo diff --quiet
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Tracked working file changes or Git error'
    }
    git -C $repo diff --cached --quiet
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Staged changes or Git error'
    }

    git -C $repo fetch origin $branch
    if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Git fetch failed' }
    git -C $repo merge --ff-only "origin/$branch"
    if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fast-forward failed' }

    $tool = Join-Path $repo 'Python\tools\diagnose_disposable_full_workbook_recovery_native.py'
    $preview = Join-Path $repo 'Excel\previews'
    if (!(Test-Path -LiteralPath $tool -PathType Leaf)) {
        throw 'SAFETY STOP: Native diagnostic missing'
    }
    if (!(Test-Path -LiteralPath $preview -PathType Container)) {
        throw 'SAFETY STOP: Preview folder missing'
    }
    $output = Join-Path $preview ('DIOMIL_SYNTHETIC_ROLLBACK_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
    if (Test-Path -LiteralPath $output) {
        throw 'SAFETY STOP: Output already exists'
    }

    # This is the NEW opt-in terminal Excel writer, not the previously GREEN
    # ZIP-only default. No H10 or existing workbook is opened by the tool.
    python $tool --output-dir $output --native-terminal
    $nativeExit = $LASTEXITCODE
    "FICTIONAL_NATIVE_TERMINAL_EXIT_CODE=$nativeExit"
    "FICTIONAL_NATIVE_TERMINAL_OUTPUT_DIR=$output"
    if ($nativeExit -ne 0) {
        throw 'SAFETY STOP: Preserve ALL fictional artifacts for review'
    }
}

Invoke-DiomilFictionalNativeTerminal
