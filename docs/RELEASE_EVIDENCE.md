# Release evidence

This is a historical template from the audit-remediation branch. See `docs/RELEASE_CHECKLIST.md` for current release requirements and evidence.

## Evidence status

| Evidence item | Status |
|---|---|
| Commit and branch | See final commit in release response |
| Local package/VBA synchronization tests | Record by rerunning the package suite |
| Desktop Excel compile/run | NOT AVAILABLE |
| Physical button acceptance | NOT AVAILABLE |
| Source preservation and rollback | NOT AVAILABLE |
| Workflow run URL/report | NOT AVAILABLE |
| Branch protection | NOT VERIFIED |
| Historical privacy approval | REQUIRES OWNER |

## Required evidence package

A reviewed desktop Excel run must retain:

- Commit SHA
- Workflow run URL
- Windows and Excel versions
- Runner name
- Machine-readable report
- Human-readable log
- Test start and finish UTC times
- Individual pass/fail/skipped outcomes
- Source-workbook before/after preservation snapshots
