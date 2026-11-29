

## 4.267 Native runtime readback: Windows path case normalization — 29/11/2026

The operator's next native Excel run narrowed the runtime mismatch to one character:
- 105 expected lines and 105 actual lines.
- First difference line 9, column 30.
- Expected U+0050 (`P`); actual U+0070 (`p`).
- Both lines were 77 characters long.
- The difference was inside the quoted Windows path segment `\Python\tools\patient_program_bridge.py`; no other difference was reported before that point.

The Windows filesystem is case-insensitive for this path segment. Updated all three fallback candidates in `PATIENT_PROGRAM_MODULE_CODE` to use lowercase `\python\tools\...`, matching the actual VBA CodeModule readback instead of weakening the source comparison. Added a focused test that all three candidates use the lowercase spelling and no uppercase spelling remains.

Commits: `2f9fa8d6fb28cdd5afd7dc0d3d291a43013c31ad` (runtime literals), `a1db90f0d70b0bafac0f23ac00fdf65500d0a367` (initial path test), `3b885f5455a75cbbee7f56ac2a1297d5ad949b5c` (corrected single-backslash test literals).

The first CI run for the prior source-mismatch helper tests exposed a test-fixture mistake: Python strings contained literal backslash-n instead of actual newline separators. Corrected those test literals in commit `1b45911cbd6924fd93a6f12f91674feeff736d2d`. Do not count that as a product-code regression; verify the newest CI run for the corrected tests and lowercase path change.

**Next PC action after newest CI is GREEN:** pull the branch and rerun the same native diagnostic with the existing `$source` and `$output` variables. The previous failed diagnostic removes its own output copy. If the runtime source check passes, the diagnostic proceeds to the UserForm source and designer checks; capture any next SAFETY STOP verbatim. Do not change the strict equality gate or manually edit VBA.

The current native attempt is not yet GREEN. No form launch, patient-data write, grouped save, or operational acceptance has occurred.
