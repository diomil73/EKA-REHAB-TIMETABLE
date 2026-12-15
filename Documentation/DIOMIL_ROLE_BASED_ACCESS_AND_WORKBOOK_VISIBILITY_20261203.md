# DIOMIL — Role-based access, PIN authentication and workbook visibility
Date: 2026-12-03
Status: requirements captured; design only; no Excel/VBA/authentication code changed

## 1. Deployment and identity facts supplied by the operator

- The target PC has one Windows user: the operator (Superuser).
- An administrator credential is available for a future reviewed Windows service installation. It has not been shared and no elevation has occurred.
- Other staff will use the same Windows session/application on this PC.
- The application must present seven access categories at startup.
- Superuser is the operator and has a private code.
- Each professional category has one shared four-digit PIN, managed by the responsible person for that specialty. The operator explicitly accepts that the specialty lead is responsible for controlling and distributing that PIN.
- Superuser has a separate private PIN.
- Observer enters with an empty PIN and pressing Enter; this opens the passwordless Observer session.
- The Observer PIN box also accepts a separate, special Administrator PIN. Entering that PIN opens the administrative Observer session, which can view the patient-progress sheet.
- No PIN values have been supplied or stored in this requirements document.

Because every person uses one Windows account and each specialty shares one PIN, the application can reliably identify the authenticated role/category, but **cannot prove which individual within that specialty performed a particular action**. Audit records must say which role PIN authenticated the session, not claim an individual identity. Responsibility for the shared specialty PIN rests with that specialty's designated lead, as the operator specified. If individual attribution later becomes necessary, individual accounts/PINs must be introduced.

## 2. Seven startup categories and permission matrix

| Category | Role | Permitted changes |
|---|---|---|
| 0 | Superuser (operator) | All sheets, all columns, all administrative and application actions |
| 1 | Physiotherapists | Only Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό πρόγραμμα |
| 2 | Occupational therapists | Only Εργοθεραπεία |
| 3 | Speech therapists | Only Λογοθεραπεία |
| 4 | Psychologists | Only Ψυχολογία |
| 5 | Special physical-education instructor | Only ΕΦΑ |
| 6 | Observers | No data changes |

These are **write permissions**, not a complete statement of each role's read/visibility scope. Printing is deliberately separate and is not limited to each role's editable columns.

### Common Master printing

- Every category may print the **Master**.
- This is the common print surface for all roles; it does not grant edit access to the Master or to columns outside that role's write scope.
- The exact Master print workflow/layout is to be preserved when implementing role restrictions.

### Additional read/visibility scope

- **Superuser:** sees every workbook sheet and all information, including therapist statistics and patient statistics.
- **Physiotherapists:** in addition to the Master, can see the therapy-replacement mechanism and the **Daily Therapist** sheet/view (daily therapist timetable). Their write access remains restricted to Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά and Απογευματινό πρόγραμμα.
- **Administrator Observer:** can see the patient progress sheets, with the associated progress information and views needed for that function. This is separate from ordinary Observer.
- **Ordinary Observer:** can enter without a PIN, cannot make changes, and has the common Master print access.

The read/visibility scope of Occupational Therapists, Speech Therapists, Psychologists and the Special PE instructor beyond the common Master is not yet fully specified. Do not infer that they can see only their editable columns, or that they can see every clinical sheet. Resolve this against the workbook's existing design and the operator's prior instructions before implementing access.

The spelling and exact workbook sheet/column identifiers must be mapped against the actual workbook schema before implementation. Role 1's five named write scopes must remain distinct authorization targets even if displayed in combined or multi-day cells.

## 3. Observer and administrator-progress access

Ordinary Observer is passwordless: selecting Observer, leaving the PIN field empty and pressing Enter opens a read-only session. The common Master remains printable. No data changes are allowed.

The Observer PIN box also accepts a separate, dedicated Administrator PIN. Entering it opens the Administrator Observer session. This session may view the patient-progress sheets and the associated progress information/views needed for that function. It remains read-only unless additional write permissions are explicitly agreed later.

All roles print the common Master. This common print entitlement does not grant visibility of other sheets. Superuser sees all sheets and therapist/patient statistics. Physiotherapists additionally see the therapy-replacement mechanism and Daily Therapist. The exact read/visibility scope of Occupational Therapists, Speech Therapists, Psychologists and Special PE beyond Master remains to be mapped from the existing workbook and prior instructions.


## 4. PIN security requirements

The operator requests one shared four-digit PIN per professional specialty, a separate Superuser PIN, and a separate Administrator PIN in the Observer field. A four-digit PIN has only 10,000 possible values and is weak if used as the sole credential. A shared specialty PIN also means actions can be attributed only to the specialty role, not to an individual. The operator accepts responsibility being assigned to the specialty lead who controls the shared PIN. If this design is retained, every PIN must be protected by all of the following:
- separate PIN values for each specialty, Administrator and Superuser; never reuse one PIN across roles;
- server/service-side verification, not a VBA-only check or workbook cell;
- salted, deliberately slow password hashing (Argon2id where supportable, otherwise an approved PBKDF2 configuration);
- strict online attempt throttling, escalating delay and temporary lockout;
- no PINs in logs, workbook cells, source code, environment variables, or chat;
- secure PIN enrollment/change/reset, with Superuser-controlled recovery and audit;

### PIN change and forgotten-PIN recovery flow (operator requirement)

- Each professional specialty can change its own shared PIN by entering the **current specialty PIN**, then entering the **new four-digit PIN** and confirming the new PIN.
- If the specialty PIN has been forgotten, the change-PIN workflow accepts the **Superuser PIN in place of the old specialty PIN**. After successful verification, the responsible user can set and confirm a new PIN for that selected specialty.
- The Superuser PIN is a recovery override **only inside the PIN-change/recovery workflow**. It must not silently authenticate the user as that specialty, grant the specialty's edit permissions, or act as a general bypass for ordinary role access.
- The override applies to professional specialty PINs (roles 1–5). The Superuser PIN itself and the separate Administrator PIN have their own distinct change/recovery rules; do not assume the specialty override changes those credentials.
- Record an audit event stating which specialty PIN was changed and whether authorization used the old specialty PIN or the Superuser recovery override. Never record the entered PIN or its hash. Rate-limit recovery attempts as strictly as ordinary PIN attempts.
- After a specialty PIN is changed, invalidate any active sessions authenticated with the old PIN for that specialty, so a forgotten/compromised old PIN cannot continue to authorize writes.
- A PIN change affects only the selected specialty's credential; it must not alter role permissions, workbook visibility, cell protection, or existing approval/history records.
- automatic session expiry/lock when staff switch or leave the workstation;
- audit events for successful/failed authentication, authenticated role, denied attempts, edits, printing and privileged sheet access. Do not label an action with an individual staff identity when only a shared role PIN was used.

A six-digit or longer PIN/passphrase is safer. The requested four-digit format is recorded as an accepted design preference, subject to explicit residual-risk review before production. PINs authenticate an application role on this shared PC; they do not prove a separate Windows identity or identify the individual using a shared specialty PIN.

## 5. Enforcement boundary

The UI may hide unavailable sheets and disable unauthorized controls, but that is not the security boundary. Every write and privileged read must be independently authorized by the trusted local service using the authenticated session identity and a server-side policy. Excel/VBA must not be able to grant itself a role, bypass the service, or write directly around the authorization layer.

- Superuser: full access, including role/PIN administration and all sheets.
- Professional roles: edit only their designated treatment write scopes. Their read/visibility permissions are separate and follow the explicit read matrix above.
- All roles: may print the common Master.
- Ordinary Observer: no writes; Master print only.
- Administrator Observer: read-only access to patient-progress sheets and their associated progress views; common Master printing is allowed. Printing the patient-progress sheets themselves remains unspecified until the operator confirms it.
- Physiotherapists: read access to the replacement mechanism and Daily Therapist; edit only their five designated scopes.
- Superuser: full visibility and control, including therapist and patient statistics.
- Print access to the common Master does not confer read or write access to other sheets; printing never expands editing scope.
- Unauthorized sheet access, direct range edits, macro calls, stale sessions and service-unavailable writes must fail closed.

Hidden sheets, worksheet protection, locked cells and VBA checks are defense-in-depth/usability measures only; they are not substitutes for service-side authorization.

## 6. Session and switching behavior

The startup role picker is a category selector, not proof of identity. For roles requiring PINs, the user must authenticate before entering the working session. Switching staff, changing role, leaving the workstation, locking the screen, or timing out must invalidate the previous authorization context. Do not retain the last user's permissions for the next person.

For Observer, an empty PIN followed by Enter opens a no-PIN read-only print session. Entering the dedicated Administrator PIN in the same field followed by Enter opens the Administrator Observer read-only session and exposes the patient-progress view. The Administrator PIN must be checked by the trusted service and must not be confused with a specialty or Superuser PIN.

## 7. Cell locking and worksheet protection: deferred requirements

The operator states that earlier detailed instructions exist concerning which cells are locked/unlocked and how cell protection should behave. Those historical instructions must be located and reviewed before any implementation of worksheet protection, cell locking, editability, or role-specific write enforcement. Do not recreate, simplify, or override those earlier instructions from memory. At the implementation stage, reconcile the original instructions against the actual workbook structure and current role matrix, identify any conflicts explicitly, and preserve the original intent. The operator will revisit these details when that implementation stage is reached.

## 8. Required acceptance tests before enabling the feature

- Each role can edit only its exact permitted columns and cannot edit adjacent/unrelated columns.
- Role 1 can edit all and only the five specified scopes.
- Roles 2–5 can edit only their respective columns.
- Ordinary Observer cannot edit through UI, VBA entry points, direct range operations, or service calls; can print the common Master.
- Administrator progress access is denied to ordinary Observer and allowed only after the dedicated Administrator PIN; Administrator Observer can view the progress sheets and associated progress views.
- All roles can print the common Master; this does not expose other sheets.
- Superuser alone can see all sheets, including therapist/patient statistics, and administer roles/PIN reset.
- Physiotherapists can see the therapy-replacement mechanism and Daily Therapist, while edit rights remain limited to the five agreed scopes.
- Invalid PIN, brute-force attempts, lockout, expired session, role switching and service outage fail closed.
- A staff member cannot inherit another person's session after switching.
- Every successful/failed authentication and privileged action is auditable without recording the PIN; shared specialty PIN sessions are attributed to the role, not an individual.
- Workbook reopen, copied workbook, macro-disabled mode, direct VBA invocation and stale workbook state cannot bypass server-side checks.
- No role's access is inferred from worksheet visibility, typed name, initials or a user-selectable category.

## 9. Open decisions

1. Confirm whether the role PINs are intended for this single PC only or must eventually work on multiple PCs.
2. Confirm the final workbook sheet/column mapping for each role before implementing enforcement.

Printing rule is now clarified: **everyone prints the common Master**. Read access differs by role; the Master print entitlement does not grant visibility of all workbook sheets. Superuser sees all sheets and therapist/patient statistics; Physiotherapists additionally see the therapy-replacement mechanism and Daily Therapist; Administrator Observer sees patient-progress sheets and associated progress views.

The operator has now explicitly chosen shared four-digit PINs per specialty, with responsibility assigned to each specialty lead. The system must preserve this as the current requirement and clearly document the audit limitation: it can identify the role but not the individual staff member.

## 10. Current implementation state

A pure deny-by-default role access policy contract now exists in `Python/rehab_core/application_access_policy.py`, with synthetic tests in `Tests/test_application_access_policy.py`. It encodes only the currently confirmed logical read resources and write scopes; unspecified read access for OT/Speech/Psychology/Special PE is limited to the common Master. It is not authentication, PIN verification, a service, workbook sheet/column mapping, or enforcement. It is not connected to Excel/VBA or any write path. The earlier worksheet protection write-path map remains the source baseline for future cell-locking work.

No startup UI, PIN system, Windows service, sheet visibility, worksheet protection or Excel/VBA write path has been implemented or changed. The SQLite approval adapter remains a prototype; the Windows service has not been installed. Grouped Save and shared-slot approval actions remain disabled pending the production trust and integration gates.


### 2026-12-03 — pure role-policy contract CI verification

Code/test commit: `944833a526a8890a5f9b40aaffc07177a85a6c74`. Exact-head GitHub Actions run `47202409928`: **4/4 jobs SUCCESS**. Windows full regression: **3,415 passed, 30 warnings**. Ubuntu full regression: **3,414 passed, 1 skipped, 30 warnings**. Synthetic safety: **233 passed** on Windows and Ubuntu. This verifies the pure logical policy contract only. It does not provide PIN authentication, Windows service identity, service-side enforcement, workbook cell mapping, sheet protection, or Excel/VBA integration.


### 2026-12-15 — Operator Windows Service prerequisites, read-only local result

The operator executed the existing non-mutating
`Python/tools/diagnose_shared_slot_service_prerequisites.py` from exact
local Git HEAD `dd1675345f60dee2beda6ebe806c669884cfcdb2`
(exit 0). Actual PC report:
```json
{
  "elevated_admin_token": false,
  "is_windows": true,
  "program_data_available": true,
  "pywin32_service_module_available": true,
  "read_only": true,
  "service_control_executable_available": true,
  "service_create_access": false,
  "status": "PREFLIGHT_ONLY"
}
```
`WORKBOOKS_OPENED=NO`, `SERVICES_INSTALLED=NO`,
`SERVICES_MODIFIED=NO`, `OPERATIONAL_ACCEPTANCE=NO`.
Interpretation: Windows environment, `ProgramData`, service-control
executable and pywin32 service module are available; the **current
unelevated PowerShell token cannot create a Windows service**.
This is expected for a standard operator session, **not an
authentication or deployment failure**. Do not request or transmit
administrator credentials. Service installation, privileged PIN
enrollment and session authorization remain unimplemented and would
require separately reviewed elevation only when the real service
package and trust boundary are ready. Neither UI-selected roles nor
pure Python policy confer an authenticated Windows service identity.
No workbook authorization, operational or privacy approval is gained.


### 2026-12-15 — First independent PIN cryptographic primitives (not a service)

Following the local read-only service prerequisites, implemented a small
**non-operational** `Python/rehab_core/pin_credential_primitives.py`:
- Five specialty roles accept **exactly four ASCII digits** and store only
  independently salted, 600,000-iteration PBKDF2-HMAC-SHA256 verifiers.
- The Superuser and Administrator Observer have independent credential
  roles; ordinary Observer cannot enroll a PIN.
- An explicit `rotate_specialty_pin` flow accepts the current specialty
  PIN or the real Superuser credential *only for changing a specialty PIN*;
  it verifies new PIN confirmation and blocks reusing the current PIN.
  A Superuser PIN does not authenticate a specialty session.
- It returns a fresh immutable verifier, never edits a workbook, never
  updates a stored credential and never creates/authenticates a session.
- Synthetic unit tests use fictional codes only; no real user PINs are
  collected or saved. Code commit `d82cda82`, tests `67b2cbb0`.

**Critical missing trust boundaries:** this is NOT the local Windows
service or an enabled PIN/login implementation. Enrollment and storage
remain absent; unique-PIN checks across all enrolled roles are not yet
implemented; all requests still require online attempt throttling,
auditing, atomic durable replacement, session expiration/revocation and
service-side authorization for every privileged read and workbook write.
No invocation path from Excel/VBA or operator UI has been added. Never
treat `PinCredential.verify` alone as sufficient authentication on
a shared PC and never enable the PIN menu based on these primitives.
The previously observed standard (unelevated) Windows account is not
eligible to install a service without separately reviewed elevation.
Operational acceptance, privacy acceptance and the 8/72 demo scope
remain unchanged. CI on the newly added source/tests is independent.


### 2026-12-15 — Local pure-Python PIN/session transition prototype prepared

The operator confirmed the *previous*, isolated credential/policy tests
on the real PC: `30 passed in 18.95s`,
`PIN_POLICY_TEST_EXIT_CODE=0`, HEAD
`becef711ea8c2bfb84ddd7d21e17582d0f9a530e`,
real PINs NO, services installed NO and private workbooks opened NO.
This closes the **cryptographic PIN-primitives-focused operator test**
only, not login/role enforcement.

A next **isolated disposable, in-memory** prototype now exists at
`Python/rehab_core/pin_session_prototype.py` with fictional tests
`Tests/test_pin_session_prototype.py` (commits `2590e2d5`,
`5acbd283`). It models empty-PIN Observer; dedicated Administrator
PIN in the Observer field yielding *read-only* Administrator Observer;
role-specific specialty verification; one active capability on a
shared PC; fixed session TTL, workstation lock and role-switch
invalidation; per-role limited consecutive attempts and temporary
lockout; specialty PIN rotation with current PIN or scoped Superuser
recovery; complete capability revocation after PIN rotation. Role
read/write predicates use the already approved `application_access_policy`.
Tests use only synthetic credentials.

**Non-operational status:** The prototype uses an in-memory Python
object, not durable protected credential storage, service-owned
authorization or a real authentication boundary. Its throttling state
is memory-only and can be reset by process restart. It has no durable
audit, independent process identity, IPC peer authentication, session
locking across service instances, service lifecycle, PIN uniqueness
checks across roles, secure PIN recovery workflow or native Excel/VBA
write/read entrypoint enforcement. Do **not** connect it directly to
Excel/VBA or treat returned tokens as clinical permissions. Never
install/start a Windows service or enroll real PINs based on this code.
CI and operator focused tests must pass separately. D08 and overall
operational/privacy acceptance remain open (8/72).


### 2026-12-15 — Operator in-memory PIN session test GREEN; failed-switch stale-session fix

The operator ran the focused session tests at
`64053d0a61a5c31db2d05c34b3a72e8794402515`:
`8 passed in 18.98s`, `PIN_SESSION_TEST_EXIT_CODE=0`,
`DIOMIL_PIN_SESSION_PROTOTYPE=GREEN`; no real PINs, Windows service,
private workbook or macros. The result closes those eight initial
synthetic tests, NOT production identity enforcement.

A follow-up security review found a **stale session issue** in the
prototype: `login` previously revoked the old role only *after*
successfully validating the new PIN. A failed, invalid or rate-limited
staff switch could leave the previous writer token active on the
shared Windows account. Corrected `pin_session_prototype.py` so
**every login attempt invalidates the previous capability first**,
before clock, role, PIN or throttle verification. Negative tests cover
wrong specialty PIN, bad Administrator PIN in the Observer field,
invalid role selector and rate-limited switch; all require the prior
writer capability to become invalid. Code `e193d38b`, focused tests
`445a48c2`. CI and operator evidence for this corrected variant
remain separate; do not describe the old eight-test run as evidence
for the new fix.

The safe boundary remains unchanged: an isolated in-memory model, not
an installed/verified local service or effective Excel/VBA enforcement.
It lacks durable throttle state, secure storage, audit, IPC/peer auth
and actual session lifecycle integration with Excel. No privileged
action, service install, real PIN or workbook write permitted.
D08 and operational/privacy acceptance remain open (8/72).


### 2026-12-15 — Operator stale-session fix GREEN and typed authorization request prototype

The operator confirmed the four *new* failed-switch negative tests at
`46e5ef5f9d55a25bf67c06db0b8167c176293ac8`:
`4 passed, 8 deselected in 11.65s`,
`STALE_SESSION_SECURITY_TEST_EXIT_CODE=0`,
`DIOMIL_STALE_SESSION_PROTECTION=GREEN`; no real PINs, workbook,
Windows service, macros or operational authorization. This closes
only the specific stale-capability-switch regression scope.

Added a *distinct*, isolated logical request authorization model:
`Python/rehab_core/session_request_gate_prototype.py` (source
`57c0ba44`) and fictional focused tests
`Tests/test_session_request_gate_prototype.py` (commit
`8a992b6f`). It accepts only typed enum `RequestKind.READ`,
`WRITE`, `PRINT`, paired with exact approved `ReadResource` or
`WriteScope` enums. Permission always comes from a live session
capability managed by `PinSessionPrototype`, never the UI-selected
role or string/mapping. It denies missing, forged, expired, switched,
workstation-locked and PIN-rotated tokens, unrecognized scope names,
mixed request types, non-Master print requests and unauthorized
specialty scopes. Observer Master print and Administrator-Observer
progress *read-only* follow the already documented access matrix;
Superuser broad READ/WRITE remains limited to explicit typed logical
resources and all roles print the **common Master only**.

**Important boundary:** no trusted Windows service, IPC endpoint,
credentials store, durable PIN throttle/audit or execution dispatcher
exists yet. Even a `permits=True` result is a pure synthetic predicate,
not permission for clinical operations. No role policy or privilege
is wired into Excel, VBA, service endpoints or any live file. The
new checks require independent CI and focused PC validation, not
reuse of the earlier green PIN tests as evidence. PIN rollout and D08
remain NOT OPERATIONALLY ACCEPTED; total 8/72.


### 2026-12-15 — Operator typed request tests GREEN; session-to-workbook read-surface map added

Operator confirmed the new isolated request authorization tests on Windows
for exact HEAD `eec498efd2c86fb2fa36c0abfad02bcd1e143889`:
`8 passed in 15.78s`, `REQUEST_AUTHORIZATION_TEST_EXIT_CODE=0`,
`DIOMIL_SESSION_REQUEST_GATE=GREEN`, real PINs/workbooks/service/macros
all NO. This proves only the pure typed request authorization fixtures,
not any real Excel enforcement.

Next, `Python/rehab_core/workbook_session_surface_gate.py` (commit
`ab4df036`) binds the existing documented
`workbook_access_surfaces.SHEET_READ_RESOURCES` and
`MACRO_READ_RESOURCES` classifications to a live, already-verified
`SessionRequestGate`. It also models Master-only printing. Exact
registered sheet and macro names are required. Unlike the older
Superuser-oriented informational access map, this **new exposed-surface
design gate deliberately denies unclassified macro identifiers even
for Superuser**, because an unregistered public VBA procedure might
write clinical data or alter files. It does NOT split macro names at
`!`: workbook-qualified OnAction ownership remains a separate native
workbook control contract. No sheet/macro contents or user data are
read. Tests at `Tests/test_workbook_session_surface_gate.py`
(commit `fd729aab`) cover Observer, Physiotherapy, Administrator
Observer, Superuser, unknown macro, forged/qualified macro, stale
session, failed role switch, expired session, lock and PIN rotation.

**Crucial limit:** Some preclassified 'report' VBA macros may render
sheets or export a new workbook; the registry is an abstract access
policy, not proof that such VBA effects are harmless. No macro
execution, Excel renderer or native authorizer was added. This
remains a standalone Python in-memory model, NOT a secure endpoint,
service-enforced clinical authorization, role-specific VBA patch,
native demo acceptance or safe enablement of a writer. CI and operator
tests are independent. Workbooks unchanged; D08, 8/72 and privacy /
operational acceptance remain unchanged.


### 2026-12-15 — Workbook session mapping local GREEN; persistent export separated from reads

The operator ran the eight *new* workbook/session-surface tests at
`d41adfc20f43a068fce98ed05acc609a85b64944`:
`8 passed in 18.72s`,
`WORKBOOK_SESSION_GATE_TEST_EXIT_CODE=0`,
`DIOMIL_WORKBOOK_SESSION_SURFACES=GREEN`; no real PINs, service,
private XLSM or macro execution. This closes only the pure in-memory
session-to-known-sheet/macro scope.

A targeted source review of the canonical
`therapist_history_report_vba.py::ExportManagementOnlyWorkbook`
revealed it is **NOT a read-only macro**: it calls
`ThisWorkbook.Save` and runs the standalone Python exporter through
`WScript.Shell` to create an output XLSX. It was still listed in the
previous generic `MACRO_READ_RESOURCES` inventory. New targeted
hardening `Python/rehab_core/workbook_session_surface_gate.py`
(implementation `ed8d8cc6`) adds a fail-closed effectful-macro
exclusion: the pure read-session gate now **refuses**
`ExportManagementOnlyWorkbook` even for Superuser, despite the old
information-only registry entry. Distinct authorization, workbook
persistence ownership, privacy review, audit and export validation
will be necessary for this operation. Focused source-anchored
negative tests `ad32e553` ensure the exclusion remains attached
to the actual VBA Save/external-process behavior.

Other report render/chart entrypoints can also mutate report-sheet
projections and must undergo separate precise side-effect classification
before a future service executable macro dispatcher is considered.
This model does not invoke any macro and is NOT a deployed security
control. Do not equate role read entitlements to write-safe VBA
execution. D08 remains pending, no clinical permissions are enabled
and overall acceptance stays 8/72 (privacy/operational NO).


### 2026-12-15 — Management export focused test GREEN; report render/chart side-effects segregated

The operator executed the focused, previously untested export-read guard
at exact local HEAD `01cbfdd7d74684f2be1ed71b5bb5db484758479b`:
`1 passed, 8 deselected in 5.39s`,
`MANAGEMENT_EXPORT_GUARD_TEST_EXIT_CODE=0`,
`DIOMIL_MANAGEMENT_EXPORT_READ_GUARD=GREEN`.
No real PIN, workbook, service, VBA execution or clinical authorization.

Further direct inspection of the canonical VBA sources found that
`OpenPatientHistoryReport` and `ShowPatientHistory...` invoke the
report-rendering worker; `ShowSelectedPatientChart` temporarily
unprotects/updates a report chart; therapist-history and management
`Show...` macros invoke `RenderTherapistHistoryReport`, which also
materializes reports; `HighlightSelectedTherapistRow` unprotects
and writes a report control cell; and
`ExportManagementOnlyWorkbook` saves the source workbook and launches
an external exporter. **These are effectful actions**, not inherently
safe pure read requests, even if they require report-view entitlement.

Accordingly the isolated `WorkbookSessionSurfaceGate` now excludes
all known report render/chart/export macros from its **pure read macro**
authorization path (source `a7f96191`, regression tests
`de857ec4`). That does not revoke the Superuser's intended functional
report privileges: they must be implemented later through a separately
reviewed service-owned operation gate that covers rendering,
persistence, export privacy and audit. The pre-existing informational
`MACRO_READ_RESOURCES` remains unchanged; only the new session-aware
*read-only execution predicate* is narrowed. Existing navigation to
Master / Daily Therapist remains modeled as a separate limited group,
but its shell/view side effects require native functional review too.

No change to the actual VBA, Excel reports, data, authorization service
or workbook has been made. CI/PC evidence for these new changes is
independent. No role authentication is operational; D08 and overall
privacy/operational acceptance remain NO, accepted 8/72.


### 2026-12-15 21:49 Athens — Local report effects gate GREEN

Operator synced `d565ec6edd024fe19cc9e6438326f0a01b1aadeb` and ran
the focused report-side-effect classification tests on the Windows PC:
```text
2 passed, 8 deselected in 6.42s
REPORT_EFFECTS_GATE_EXIT_CODE=0
HEAD=d565ec6edd024fe19cc9e6438326f0a01b1aadeb
PRIVATE_WORKBOOKS_OPENED=NO
MACROS_EXECUTED=NO
WINDOWS_SERVICE_INSTALLED=NO
OPERATIONAL_ACCEPTANCE=NO
DIOMIL_REPORT_EFFECTS_GATE=GREEN
```
Closes only the two new synthetic report-effect read-gate checks.
No native macro execution, worksheet permission enforcement, service
identity or privacy acceptance has been demonstrated. Do not re-run
these focused tests absent a code change. Next work should classify
effectful report operations separately from read entitlement while
retaining fail-closed execution: policy eligibility is never permission
to run VBA or export data. D08 and 8/72 unchanged.


### 2026-12-15 — Explicit effectful report VBA inventory, execution disabled

Added source-reviewed report-effect contract
`Python/rehab_core/report_effect_operation_contract.py`
(commit `6a66a497`) with synthetic tests
`Tests/test_report_effect_operation_contract.py` (commit
`e673a747`). This classifies **every** macro already excluded by
`NON_READ_ONLY_MACROS` as one of report rendering, chart mutation,
selection-cell mutation, or workbook-save/external-file export. A
module import consistency check fails closed if a macro is missing,
duplicated or drifted from the current report-macro inventory.
Each operation preserves the existing `ReadResource` identity but
`executable=False` for all roles, including Superuser.
The only exposed functions inspect effect metadata or return a
hard-disabled execution flag; there is no action executor, Excel
handler, security service or privileged operation path.

This is inventory/classification, not a way to turn VBA report
commands on. Actual authorization still requires a trusted local
service, role-session verification, report projection ownership,
controlled transaction boundaries, export privacy, audit and native
acceptance. The original workbook and macro handlers are unchanged.
Synthetic CI and operator tests for the new contract remain separate.
D08 and operational/privacy acceptance remain open (8/72).


### 2026-12-15 — Operator report operation inventory 14/14 GREEN; separate eligibility contract

The operator ran the focused synthetic report effect inventory tests at
`b184b8989bf82b2fc756e4d4ebdd461d5612c497`:
`14 passed in 2.68s`, `REPORT_OPERATION_CONTRACT_EXIT_CODE=0`,
`DIOMIL_REPORT_OPERATION_CONTRACT=GREEN`.
Private workbooks NO, real PINs NO, VBA macros NO, Windows service NO,
operational acceptance NO. This closes the isolated inventory gate
without re-running the same 14 tests.

Next added a distinct `Python/rehab_core/report_operation_session_gate.py`
(implementation `20f06fcf`) and fictional unit tests
`Tests/test_report_operation_session_gate.py` (commit
`1769d324`). Given an exact named effectful report operation, it
checks whether the active, authenticated **in-memory** role has the
underlying report READ entitlement, then independently returns
`executable=False` for **every** operation, including Superuser.
Observer and physiotherapy roles cannot request the private statistics
work; Administrator Observer patient-progress view is not patient
statistics. Bad, stale, forged, expired and switched sessions fail
closed. Classification is a policy prototype only, not a way to invoke
VBA, generate an XLSX, render reports or request execution.

**No trusted dispatcher is implemented**: service identity, protected
PINs, durable throttling, audit, secure IPC, native workbook transaction
and export privacy gates remain absent. A positive
`eligible_to_request` must never be treated as execution authority,
a UI-enable signal or permission to write clinical data. This stage
does not modify the XLSM or raise demo acceptance; 8/72, D08 open.
CI/PC evidence for this new file remains independently required.
