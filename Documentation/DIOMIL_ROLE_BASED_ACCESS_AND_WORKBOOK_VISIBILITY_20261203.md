# DIOMIL — Role-based access, PIN authentication and workbook visibility
Date: 2026-12-03
Status: requirements captured; design only; no Excel/VBA/authentication code changed

## 1. Deployment and identity facts supplied by the operator

- The target PC has one Windows user: the operator (Superuser).
- An administrator credential is available for a future reviewed Windows service installation. It has not been shared and no elevation has occurred.
- Other staff will use the same Windows session/application on this PC.
- The application must present seven access categories at startup.
- Superuser is the operator and has a private code.
- All non-Observer categories use a four-digit PIN to authorize changes.
- Observer enters without a PIN and may print only.
- An administrative observer is intended to have additional read access to a patient-progress sheet.

Because every person uses one Windows account, Windows logon identity alone cannot distinguish staff members. Application authentication must therefore establish the staff identity. A role-only/shared PIN is insufficient for reliable attribution of approvals or audit history. Preferred design: one distinct PIN per named staff member, with the assigned role and permitted scope stored in protected service-side policy. No PINs are to be stored in plaintext or embedded in the workbook/VBA.

## 2. Seven startup categories and permission matrix

| Category | Role | Permitted changes |
|---|---|---|
| 0 | Superuser (operator) | All sheets, all columns, all administrative and application actions |
| 1 | Physiotherapists | Only Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό πρόγραμμα |
| 2 | Occupational therapists | Only Εργοθεραπεία |
| 3 | Speech therapists | Only Λογοθεραπεία |
| 4 | Psychologists | Only Ψυχολογία |
| 5 | Special physical-education instructor | Only ΕΦΑ |
| 6 | Observers | No data changes; printing only |

The spelling and exact workbook sheet/column identifiers must be mapped against the actual workbook schema before implementation. Role 1's five named scopes must remain distinct authorization targets even if they are displayed in combined or multi-day cells.

## 3. Observer and administrator-progress access

General Observer is passwordless, read-only, and print-only. The operator additionally requests an administrative observer who may open one patient-progress sheet.

This creates an authentication conflict that must be resolved: on a single shared Windows account, a passwordless Observer cannot be distinguished from the administrator. If the progress sheet is restricted to the administrator, that administrator must authenticate separately (for example, with a dedicated administrator PIN) or use a separate Windows identity. A passwordless "Administrator Observer" selection would not enforce the restriction and is not acceptable.

The progress sheet must be a narrowly scoped read-only view, not an unrestricted route to other patient, clinical, financial, or administrative sheets. Printing permissions for this view must be explicitly decided separately from viewing permissions.

## 4. PIN security requirements

The operator requested four-digit PINs for all non-Observer roles. A four-digit PIN has only 10,000 possible values and is weak if used as the sole long-term credential. If retained, it must be protected by all of the following:
- unique PIN per staff member, never one shared PIN per profession;
- server/service-side verification, not a VBA-only check or workbook cell;
- salted, deliberately slow password hashing (Argon2id where supportable, otherwise an approved PBKDF2 configuration);
- strict online attempt throttling, escalating delay and temporary lockout;
- no PINs in logs, workbook cells, source code, environment variables, or chat;
- secure PIN enrollment/change/reset, with Superuser-controlled recovery and audit;
- automatic session expiry/lock when staff switch or leave the workstation;
- audit events for authentication, denied attempts, role changes, edits, printing, and privileged sheet access.

A six-digit or longer PIN/passphrase is safer. The requested four-digit format is recorded as a requirement but must be consciously accepted as a residual risk before production. PINs authenticate an application user/role on this shared PC; they do not prove a separate Windows identity.

## 5. Enforcement boundary

The UI may hide unavailable sheets and disable unauthorized controls, but that is not the security boundary. Every write and privileged read must be independently authorized by the trusted local service using the authenticated session identity and a server-side policy. Excel/VBA must not be able to grant itself a role, bypass the service, or write directly around the authorization layer.

- Superuser: full access, including role/PIN administration and all sheets.
- Therapists: least-privilege edit scope only; no other clinical columns or sheets.
- Observer: no writes; print-only surface.
- Administrative observer: only the progress view once separately authenticated.
- Unauthorized sheet access, direct range edits, macro calls, stale sessions and service-unavailable writes must fail closed.

Hidden sheets, worksheet protection, locked cells and VBA checks are defense-in-depth/usability measures only; they are not substitutes for service-side authorization.

## 6. Session and switching behavior

The startup role picker is a category selector, not proof of identity. For roles requiring PINs, the user must authenticate before entering the working session. Switching staff, changing role, leaving the workstation, locking the screen, or timing out must invalidate the previous authorization context. Do not retain the last user's permissions for the next person.

For Observer, allow a no-PIN read-only print session. The administrator-progress view must not be reachable from this session unless the administrator has completed its separate authentication.

## 7. Required acceptance tests before enabling the feature

- Each role can edit only its exact permitted columns and cannot edit adjacent/unrelated columns.
- Role 1 can edit all and only the five specified scopes.
- Roles 2–5 can edit only their respective columns.
- Observer cannot edit through UI, VBA entry points, direct range operations, or service calls; allowed printing works.
- Administrative progress access is denied to ordinary Observer and allowed only after administrator authentication.
- Superuser alone can see all sheets and administer users/roles/PIN reset.
- Invalid PIN, brute-force attempts, lockout, expired session, role switching and service outage fail closed.
- A staff member cannot inherit another person's session after switching.
- Every successful/failed authentication and privileged action is auditable without recording the PIN.
- Workbook reopen, copied workbook, macro-disabled mode, direct VBA invocation and stale workbook state cannot bypass server-side checks.
- No role's access is inferred from worksheet visibility, typed name, initials or a user-selectable category.

## 8. Open decisions

1. Confirm whether each staff member receives a unique personal PIN (recommended), rather than one shared PIN per profession.
2. Confirm whether the administrative observer will have a separate PIN. This is required if the patient-progress sheet is genuinely restricted while ordinary Observers remain passwordless.
3. Confirm whether administrative observer may print the patient-progress sheet or view only.
4. Confirm whether the same role/PIN must work on this single PC only or eventually on multiple PCs.

## 9. Current implementation state

This document records requirements and security implications only. No startup UI, PIN system, role policy, service, sheet visibility, worksheet protection or Excel/VBA write path has been implemented or changed. The SQLite approval adapter remains a prototype; the Windows service has not been installed. Grouped Save and shared-slot approval actions remain disabled pending the production trust and integration gates.
