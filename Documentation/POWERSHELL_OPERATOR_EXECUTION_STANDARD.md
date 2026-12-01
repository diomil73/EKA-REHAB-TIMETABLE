# DIOMIL — PowerShell Operator Execution Standard

**Status:** Mandatory operator procedure  
**Applies to:** All Windows PowerShell instructions for DIOMIL  
**Last updated:** 2026-11-30

## Why this exists

The project has encountered the same failure more than once: a multi-line PowerShell compound block was pasted/executed in pieces. PowerShell returned to a new prompt before the intended block was complete, so a later else or finally was interpreted as a standalone command. A guarded workflow then continued incorrectly or its report/log handling failed. On 2026-11-28, an active Start-Transcript also prevented moving/renaming its own open file.

This is an execution-wrapper failure, not proof that the underlying Python test or workbook candidate passed or failed.

## Mandatory rules

1. **Long or safety-critical workflow: use a saved script.** Provide one complete uniquely named .ps1 file and run it once:
   ~~~powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Scripts\DIOMIL_<purpose>_<timestamp>.ps1
   ~~~
   Use process-scoped bypass only when permitted/needed by local IT policy. Do not globally weaken execution policy.

2. **Short workflow: one complete scriptblock.** The operator pastes the entire & { ... } from its opening to closing brace in one submission. Never split it across separate terminal submissions.

3. Never send or ask the operator to run an isolated else, catch, finally, closing brace, or here-string terminator. Do not provide independent follow-on commands that could execute after a prior gate failed.

4. A multi-line try/catch/finally is permitted only inside a complete saved .ps1 or a complete one-submission & { ... }. If a new PowerShell prompt appears before the expected closing brace/result, classify the run as INCOMPLETE / SAFETY STOP. Do not continue from the middle.

5. Capture a native executable's exit code immediately:
   ~~~powershell
   python <tool-and-args>
   $toolExit = $LASTEXITCODE
   if ($toolExit -ne 0) { throw "SAFETY STOP: tool exit $toolExit" }
   ~~~
   Do not run another native executable before capturing the prior code. Keep PowerShell errors and native-process exit codes distinct.

6. **Transcript lifecycle:** if Start-Transcript is used, call Stop-Transcript successfully before reading, moving, copying, or renaming that transcript. Never move an active transcript. For simple output capture, prefer redirection to a uniquely named log instead of a transcript.

7. A report status is written only after all gates and exit codes have been checked. If the wrapper itself breaks, the result is S (SAFETY STOP), not a test B. A B is valid only when the diagnostic completed and explicitly reported a negative finding. A missing report or stale variable cannot be interpreted as success or failure evidence.

8. Preserve logs and failed candidates. Never delete, overwrite, or retry a frozen artifact unless the project guide explicitly authorizes a new uniquely named candidate.

## Correct patterns

### Preferred: saved .ps1

Save the entire script, including all braces, here-strings, error handling and final status handling, then invoke it once with -File. The script owns its full control flow. It should stop at the first failed gate and leave the first diagnostic intact.

### Acceptable: one complete interactive block

Paste the complete block in one operation:

~~~powershell
& {
    $ErrorActionPreference = "Stop"
    $status = "S"

    # All validation and commands belong inside this same block.
    # Capture $LASTEXITCODE immediately after each native command.
    # Do not submit any part of this block separately.

    $status = "G"
    "FINAL_STATUS=$status"
}
~~~

This is a structural example only, not a DIOMIL test command.

## Incident references

- Documentation/DIOMIL_MASTER_CONTINUITY_GUIDE.md §3.3 and §4.253.
- Documentation/PROJECT_STATUS.md, 2026-11-08 incident: interactive continuation after a terminating throw, false-positive success banner, and subsequent one-block runbook requirement.
- Documentation/PROJECT_STATUS.md, 2026-11-28 incident: split finally, active transcript file lock and invalid FINAL_STATUS=B.
- Documentation/CURRENT_HANDOFF.md: current operator status and next action.

## Current 2026-11-28 disposition

The H10 K schema comparison of three frozen candidates is PENDING because its PowerShell wrapper did not complete. The reported FINAL_STATUS=B is invalid and must not mark any candidate BAD. Re-run only the read-only schema comparison using this standard. Earlier PREPARED digest test (1 passed) and warning diagnostic (109 passed, 1 skipped) remain green and must not be repeated without a technical reason.

## 2026-11-29 — Current patient-program native diagnostic disposition

The prior H10 K schema-comparison task is closed and must not be repeated. The current PC-only follow-up is the patient-program UserForm native diagnostic, but it must not run until the exact current branch CI is confirmed GREEN for the Auto_Open pattern and lowercase Windows bridge-path source correction. After that gate, use one complete saved `.ps1` or one complete `& { ... }` submission, fast-forward only, capture the native exit code immediately, and stop on any SAFETY_STOP. Do not split try/finally blocks or continue after a failed diagnostic. See Master Guide §4.268 and the latest DIOMIL_NEXT_SESSION_HANDOVER entry.


## 2026-11-30 — Next PC workflow: eight-output synthetic Patient Program transaction harness

The MASTER renderer and PatientProgramTransaction source-install/readback diagnostics have both passed on separate disposable workbooks. Do not repeat them. The next native PC action is only:

`python Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`

This harness has no source-workbook argument. It creates eight new synthetic XLSM files from scratch with fictional IDs, installs the two VBA modules, executes the transaction only in those synthetic files, saves/closes/reopens read-only and verifies success/rejection/rollback scenarios. It may execute macros only inside those newly generated synthetic workbooks using isolated Excel instances. Never enable macros in H10 or another patient-care workbook for this task. Close all existing Excel windows before execution, preserve all eight candidates and the full log, and stop on any SAFETY STOP. The exact current command and evidence boundary are in Master Guide §4.288.


## 2026-11-30 — Exact HEAD CI GREEN; eight-output synthetic native transaction is next

Exact branch HEAD `d4ef34ee7ae889c547e7f41eedc12c39631ca244`; GitHub Actions run `46522096891`: 4/4 SUCCESS. Windows full regression 3,208 passed / 30 warnings; Ubuntu 3,208 passed / 28 warnings; synthetic safety passed on both OS.

With all Excel windows closed, sync the branch fast-forward-only and run only:

`python Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`

Use a new timestamped directory under `Excel/previews`, capture the full transcript and native exit code, preserve all eight generated synthetic XLSM files, and stop on any `SAFETY STOP` or nonzero exit. The harness has no source-workbook argument and creates fictional-only workbooks from scratch. It may invoke macros only in those newly created synthetic candidates. Never run it against H10 or any patient-care workbook. Do not repeat either native module install/readback gate or the full regression.


## 2026-12-01 — Tracked cleanliness vs preserved untracked evidence

Do not use `git status --short` emptiness as the only sync gate. The operator's current snapshot has no tracked diff, but contains untracked logs, forensic backups, extracted VBA source, preview XLSM files and other artifacts. Preserve them all; never use `git clean`, delete, stash or reset as a shortcut.

For a safe fast-forward, separately require:
- correct branch;
- no staged or unstaged tracked changes;
- successful fetch;
- local HEAD is an ancestor of the fetched remote branch;
- no case-insensitive exact-path or file/directory ancestor collision between incoming tracked paths and the full untracked inventory;
- then `git merge --ff-only`.

An untracked file is not itself a tracked source modification. A conflicting untracked path is still a hard stop. Compute and display the collision check on the PC; do not infer it from top-level folder names.


## 2026-12-01 — Exact safe PC fast-forward block (tracked-only cleanliness; untracked collision gate)

This complete one-submission block replaces the earlier incorrect `git status --porcelain must be empty` preflight. It preserves all untracked files. It does not stash, clean, delete, reset, or overwrite them. It checks every incoming tracked path against every untracked path, case-insensitively, including file/directory ancestor collisions.

Run from the repository root in PowerShell, with Excel closed. Paste the entire block in one submission:

~~~powershell
& {
    $ErrorActionPreference = 'Stop'
    $branch = 'work/afternoon-medical-scope-20261115'

    if (-not (Test-Path -LiteralPath '.git')) {
        throw 'SAFETY STOP: Not in repository root.'
    }

    $currentBranch = (git branch --show-current).Trim()
    if ($LASTEXITCODE -ne 0 -or $currentBranch -ne $branch) {
        throw "SAFETY STOP: Wrong branch: $currentBranch"
    }

    git diff --quiet
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Tracked unstaged changes exist.'
    }

    git diff --cached --quiet
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Tracked staged changes exist.'
    }

    git fetch origin $branch
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Fetch failed.'
    }

    git merge-base --is-ancestor HEAD "origin/$branch"
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Local HEAD is not an ancestor of remote. No merge attempted.'
    }

    $incomingRaw = @(git diff --name-only --diff-filter=ACMRT HEAD "origin/$branch")
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Could not enumerate incoming tracked paths.'
    }

    # Include ignored as well as ordinary untracked files; an ignored local file can also collide with an incoming tracked path.
    $untrackedRaw = @(git ls-files --others --directory)
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Could not enumerate untracked paths.'
    }

    $incoming = @($incomingRaw | ForEach-Object {
        ([string]$_).Replace([string][char]92, '/').TrimStart([char[]]@([char]46, [char]47)).TrimEnd('/')
    } | Where-Object { $_ -ne '' })

    $untracked = @($untrackedRaw | ForEach-Object {
        ([string]$_).Replace([string][char]92, '/').TrimStart([char[]]@([char]46, [char]47)).TrimEnd('/')
    } | Where-Object { $_ -ne '' })

    $collisions = @()
    foreach ($trackedPath in $incoming) {
        foreach ($localPath in $untracked) {
            $t = $trackedPath.ToLowerInvariant()
            $u = $localPath.ToLowerInvariant()

            if (($t -eq $u) -or
                $t.StartsWith($u + '/') -or
                $u.StartsWith($t + '/')) {
                $collisions += [PSCustomObject]@{
                    IncomingTracked = $trackedPath
                    ExistingUntracked = $localPath
                }
            }
        }
    }

    Write-Host "LOCAL_HEAD=$((git rev-parse HEAD).Trim())"
    Write-Host "REMOTE_HEAD=$((git rev-parse "origin/$branch").Trim())"
    Write-Host "INCOMING_TRACKED_PATHS=$($incoming.Count)"
    Write-Host "PRESERVED_UNTRACKED_PATHS=$($untracked.Count)"
    Write-Host "PATH_COLLISIONS=$($collisions.Count)"

    if ($collisions.Count -gt 0) {
        $collisions | Format-Table -AutoSize | Out-Host
        throw 'SAFETY STOP: Incoming tracked path conflicts with an untracked local file/directory. Nothing merged.'
    }

    $excel = @(Get-Process EXCEL -ErrorAction SilentlyContinue)
    if ($excel.Count -gt 0) {
        throw 'SAFETY STOP: Excel is running. Nothing merged.'
    }

    git merge --ff-only "origin/$branch"
    if ($LASTEXITCODE -ne 0) {
        throw 'SAFETY STOP: Fast-forward merge failed.'
    }

    $localAfter = (git rev-parse HEAD).Trim()
    $remoteAfter = (git rev-parse "origin/$branch").Trim()
    if ($localAfter -ne $remoteAfter) {
        throw 'SAFETY STOP: Local HEAD does not equal fetched remote HEAD after merge.'
    }

    Write-Host "SYNC_STATUS=GREEN"
    Write-Host "SYNCED_HEAD=$localAfter"
    Write-Host "UNTRACKED_FILES_PRESERVED=$($untracked.Count)"
    git status --short
}
~~~

Important: this is only the safe source-sync step. It does not run Excel or the eight-output harness. After a successful sync, run the separate native synthetic transaction harness in a new timestamped output directory. If any gate stops, preserve all files and send the complete output. Do not improvise a cleanup.


## 2026-12-01 — Interval-aware recurring therapist conflict primitive

Added and CI-verified the isolated helper `find_recurring_therapist_interval_conflicts()` plus five focused tests. It checks cross-patient overlap by normalized provider, intersecting weekdays and 45/30-minute intervals; touching endpoints are allowed. Exact-HEAD run `46688845213`: 4/4 SUCCESS, Windows 3,213 passed / 31 warnings, Ubuntu 3,213 passed / 31 warnings.

It is not integrated into the bridge/UserForm/native transaction and does not build the effective all-patient schedule or implement shared-slot/capacity policy. Keep Grouped Save disabled. See Master Guide §4.291. No workbook/VBA/patient-care change.


## 2026-12-01 — Latest live checkpoint after interval hardening

Live documentation HEAD: `8ab6fa7cb210f2bc830ef29974d0dee796d28c31`; documentation-only exact-HEAD CI run `46690253656`: **4/4 SUCCESS**. The latest executable code/test HEAD is `afd975e1d4bb5deb8191d4ff2be274ea7a7c6726`; exact-HEAD CI run `46689840693`: **4/4 SUCCESS**. Windows full regression: **3,216 passed / 30 warnings**; Ubuntu: **3,216 passed / 28 warnings**; both synthetic safety jobs SUCCESS.

The recurring-conflict test module contains 11 tests in total, including seven interval-aware tests. No midnight-crossing rule is included. It remains intentionally unintegrated. The provider-role caveat in Master Guide §4.292 is mandatory: optional Εργο/Λογο/Ψυχ provider names are display metadata and must not be passed as exclusive physiotherapist reservations. The caller must construct provider-specific effective schedules and apply an explicit shared-slot policy first.

The last PC snapshot remains local HEAD `fdba7c7190ec3638493b4a1031f7e9bfe28e1051`, with no tracked modifications and untracked forensic backups/previews/logs to preserve. Current GitHub comparison: **22 commits ahead, 0 behind**, 12 changed tracked paths. The safe fast-forward block in this file dynamically checks all incoming paths against ordinary and ignored untracked paths, and must be used instead of the earlier empty-worktree preflight. Do not clean, stash, reset or delete any local artifacts.

Next PC-only action after sync: eight-output synthetic native transaction harness. Do not repeat the two native module installation/readback gates or the 3,216-test regression. Grouped Save remains disabled; no patient-care transaction, Gate 2 or Apply/Restore is authorized.


## 2026-12-01 — Midnight rule withdrawn after requirements review

Removed the unsupported midnight-crossing guard from `recurring_conflicts.py` and removed its dedicated test. The centre's appointment schedule is bounded by actual operating hours; no approved DIOMIL requirement calls for cross-midnight appointments. Existing interval-overlap behaviour for valid daytime appointments is unchanged. Previous 3,216-test CI result predates this correction and must not be reported as validation of the corrected HEAD. Await exact-HEAD CI. See Master Guide §4.293. No workbook/VBA/patient-care data changed.


## 2026-12-01 — Native grouped transaction VBA readback stop and forensic next action

Exact executable code/test HEAD `c0a43d2e6850d4ee90e6262893b1c7925a421430`, exact Actions run `46715816116`: 4/4 SUCCESS; Windows 3,224 passed / 30 warnings; Ubuntu 3,224 passed / 31 warnings; both synthetic safety jobs SUCCESS. This does not constitute native Excel COM acceptance.

PC sync reached `b7fdfe7cb1b81154353fd9744afa1a68a2340e31` safely: 19 incoming tracked files, 57 untracked files preserved, zero collisions. The native harness then stopped at its first single-group candidate in `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010`, log `DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010.log`, exit 2: `VBA source readback mismatch after reopen: PatientProgramMasterRender`. The macro returned and the candidate was saved, but read-only source verification failed before persisted-data assertions. The other seven cases did not run; no success manifest exists.

Preserve the output folder, XLSM and transcript unchanged. Do not open/save, delete, rename, overwrite, or rerun the native harness yet. New tool `Python/tools/inspect_patient_program_vba_readback.py` is read-only: Excel ReadOnly=True, AutomationSecurity=3, events disabled, no Save call. It compares both VBA modules against exact GitHub source, reports hashes/line counts/first differing line, column and Unicode code points, and can write exclusive text dumps to an existing folder. Three focused pure-Python tests validate newline normalization and detailed mismatch reporting.

After syncing the inspector commit, run this single forensic command sequence, not the transaction harness:

```powershell
$dir = Join-Path $PWD 'Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010'
$candidates = @(Get-ChildItem -LiteralPath $dir -Filter 'DIOMIL_SYNTH_GROUPED_SINGLE_*.xlsm' -File)
if ($candidates.Count -ne 1) { throw "SAFETY STOP: Expected exactly one SINGLE candidate, found $($candidates.Count)" }
python Python/tools/inspect_patient_program_vba_readback.py --workbook $candidates[0].FullName --dump-dir $dir
$inspectExit = $LASTEXITCODE
"READBACK_INSPECTOR_EXIT_CODE=$inspectExit"
```

Send complete output. It may add two new uniquely named text files only; it will not alter the XLSM. Stop if either dump path already exists. Do not weaken source equality/case rules until the measured diff establishes the exact Excel transformation. Retry native cases only after a narrowly tested correction. Grouped Save remains unwired/disabled; cross-patient provider/Robot semantics, shared-slot approvals, all-program-empty policy, failed-Save crash durability, real UserForm interaction and operational acceptance remain open. No Gate 2, Apply/Restore or patient-care transaction authorized.


## 2026-12-01 — VBA identifier case collision isolated; targeted native source-readback smoke added

**Exact code/test HEAD:** `9eaddd43393b6770fd9de24162d7cf9fed26b56d`. Exact GitHub Actions run `46718780446`: **4/4 SUCCESS**. Windows full regression: **3,228 passed / 30 warnings**; Ubuntu: **3,228 passed / 31 warnings**. Synthetic safety jobs: **233 passed on Windows and 233 passed on Ubuntu**.

Read-only Excel inspection found the renderer's sole first reported difference at line 238, column 18: `FirstLine` versus `firstLine`; both modules otherwise had equal line counts, and the transaction module matched exactly. Source review found the cause: the renderer function `FirstLine` and transaction module local variable `firstLine` share one case-insensitive VBA identifier. The VBE recased the renderer symbol when the second module was installed. Renamed the transaction local to `txMasterPatientDisplayLine` and added a regression guard; transaction logic/API unchanged.

New PC-only tool `Python/tools/diagnose_patient_program_vba_source_readback_native.py` installs both modules into a fresh synthetic XLSM, verifies exact source immediately after install and after the second module install, saves/closes, then reopens read-only with macros force-disabled and verifies both modules again. It requires a brand-new output directory and preserves all artifacts. It does not execute the transaction macro or access patient-care workbooks.

Preserve failed first attempt and its XLSM, readback dumps and log in `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010` unchanged. The eight-case harness is still incomplete: stopped in first case, seven not run, no success manifest. Run the new source-readback smoke first after safe sync to exact code/test HEAD `9eaddd43393b6770fd9de24162d7cf9fed26b56d`. Only after exact pre-save and post-reopen source checks are GREEN may a new eight-case harness run begin in another fresh output directory. Grouped Save remains disabled; no Gate 2/Apply/Restore or production transaction authorized.
