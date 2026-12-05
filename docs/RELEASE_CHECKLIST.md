# Release checklist and evidence

## Current release decision

**BLOCKED — NOT APPROVED FOR PRODUCTION RELEASE — DESKTOP EXCEL VERIFICATION OUTSTANDING.** This environment cannot launch licensed desktop Excel. No workflow run or reviewed desktop test report is available. Source inspection, package checks, runner API authorization failures, and documentation are not proof of integration success.

## Evidence-backed status

| Requirement | Status | Evidence / remaining work |
|---|---|---|
| Authoritative `.bas` and embedded VBA source synchronized | PASS after local sync/test | Exact text comparison except line-ending convention; require **Verify embedded VBA** in branch protection |
| Macro workbook ZIP integrity and one assigned button | PASS after local package test | `tests/test_workbook_structure.py` |
| Source transaction sheet retained; shipped summary template has no report values | PASS after local package test | Workbook package structural test; no Excel round-trip evidence |
| Published output contains counts/reconciliation/review only | NOT TESTED at runtime | Static contract test only; verify in desktop Excel |
| VBA compiles in target Excel version | NOT TESTED | Open workbook and compile/run on licensed desktop Excel |
| Candidate selection, full-path confirmation, and cancellation | NOT TESTED | Run numbered filename, candidate ambiguity, wrong-header, and user-confirmation integration cases |
| Summary ownership and collision detection | NOT TESTED | Exercise blank, owned, legacy, and unrelated-content cases |
| Backup, rollback, cleanup, and Excel-state restoration | NOT TESTED | Review every injected-failure result and recovery sheet |
| Transaction cells/formulas/formats and unrelated sheets preserved | NOT TESTED | Review before/after snapshots from disposable workbook run |
| Dollar-suffixed descriptions, round-ups, repeat execution, corrections, quantity handling, invalid-record review | NOT TESTED | Review machine-readable integration report |
| 10,000-row and larger-load timing/memory behavior | NOT TESTED | Review recorded timings, memory observations, and pass status |
| Licensed/activated Excel runner with required labels | BLOCKED | Verify in the target GitHub Actions installation |
| Test report and human-readable log reviewed | BLOCKED | No desktop Excel run is available |
| Production release | BLOCKED | Every desktop integration gate must pass |

## Required desktop evidence record

The workflow artifact must include commit SHA, workflow run URL, Windows and Excel versions, runner name, UTC start/finish times, individual test outcomes, skipped tests and reasons, the machine-readable report, and human-readable log. Store the reviewed run URL and artifact location with the release record. Never fill these fields from assumptions.

## Release sequence

1. Verify the dedicated runner labels, interactive session, activated desktop Excel, and test-only VBA project access. Do not change global macro security or Trust Center settings automatically.
2. Manually dispatch **Excel Integration Tests** against the target commit. Confirm only disposable workbook copies are used.
3. Review the report and log, including compile, button, identification/confirmation, invalid rows, repeats, source preservation, rollback, state restoration, and large-load outcomes.
4. Resolve every failure or skipped requirement and rerun. Approve production only when the evidence is complete and independently reviewed.
