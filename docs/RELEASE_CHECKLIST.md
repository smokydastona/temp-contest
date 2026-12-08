# Release checklist and evidence

## Current release decision

**BLOCKED — NOT APPROVED FOR PRODUCTION RELEASE — DESKTOP EXCEL VERIFICATION AND GOVERNANCE GATES OUTSTANDING.** This environment cannot launch licensed desktop Excel. No successful, reviewed desktop test report is available. Source inspection, package checks, runner API authorization failures, and documentation are not proof of integration success.

**Hard requirement — implemented, not verified in desktop Excel:** The summary must display each cashier ID, the total number of donations for that cashier, and the total donation dollar value for that cashier. Repeated nonblank transaction IDs represent one donation with combined dollar values; blank IDs are counted per valid line. Conflicting cashiers are an error, and a transaction with an invalid amount must be excluded and reviewed as a whole.

## Evidence-backed status

| Requirement | Status | Evidence / remaining work |
|---|---|---|
| Authoritative `.bas` and embedded VBA source synchronized | PASS after local sync/test | Exact text comparison except line-ending convention; require **Verify embedded VBA** in branch protection |
| Macro workbook ZIP integrity and one assigned button | PASS after local package test | `tests/test_workbook_structure.py` |
| Shipped fixture contains synthetic test data and a blank summary | PASS after local package test | Synthetic fixture and workbook structure tests; no Excel round-trip evidence |
| Cashier ID, donation count, and donation dollar total for each cashier | NOT TESTED at runtime | Verify every cashier's fields in desktop Excel |
| Required transaction grouping and combined dollar values | NOT TESTED at runtime | Run duplicate IDs, blank IDs, conflicting cashiers, and invalid grouped lines in desktop Excel |
| Exact duplicate source rows reject the entire nonblank-ID group | NOT TESTED at runtime | Verify every affected donation line is reviewed, distinct lines still combine, and correcting the duplicate restores totals |
| VBA compiles in target Excel version | NOT TESTED | Open workbook and compile/run on licensed desktop Excel |
| Candidate selection, full-path confirmation, and cancellation | NOT TESTED | Run numbered filename, candidate ambiguity, wrong-header, and user-confirmation integration cases |
| Summary ownership and collision detection | NOT TESTED | Exercise blank, owned, legacy, and unrelated-content cases |
| Backup, rollback, cleanup, and Excel-state restoration | NOT TESTED | Review every injected-failure result and recovery sheet |
| Error-path restoration warning | SOURCE AND SIMULATED TEST PRESENT; NOT TESTED | The test-only build simulates a failed setting report alongside an original error; exercise it in Excel and separately verify a real restoration failure |
| Transaction cells/formulas/formats and unrelated sheets preserved | NOT TESTED | Review before/after snapshots from disposable workbook run |
| Dollar-suffixed descriptions, round-ups, repeat execution, corrections, quantity handling, invalid-record review | NOT TESTED | Review machine-readable integration report |
| 162-, 5,000-, 10,000-, 25,000-, and 50,000-row timing/memory behavior | NOT TESTED | Review exact workload timings, memory observations, correctness, and environment; workbook file sizes are intentionally not measured because source copies are not saved |
| Licensed/activated Excel runner with required labels | BLOCKED | Verify in the target GitHub Actions installation |
| Physical dashboard button acceptance | NOT TESTED | Complete the manual acceptance procedure in `docs/TESTING.md` |
| Self-hosted runner isolation and protected workflow | NOT VERIFIED | Require a dedicated account, runner group and protected main; a branch-local workflow guard alone can be bypassed by modified workflow code |
| Historical fixture and artifact privacy review | INCOMPLETE | Owner reports historical data was synthetic; a repository inventory cannot independently establish provenance or inspect external copies |
| Branch protection | NOT CONFIGURED / NOT ENFORCED | The GitHub API reported `main` as unprotected and the `Main` ruleset as `enforcement: disabled`. An authorized owner must enable and verify required checks/reviews and force-push/deletion protections. |
| Production VBA free of test hooks | STATIC CHECK PASSED; EXCEL NOT TESTED | Test-only instrumentation is built into a disposable copy; manually test the production artifact |
| Performance budgets and expanded collision tests | INCOMPLETE | Collision cases are present but unrun; agree a target workload and measurable thresholds, then test in desktop Excel |
| Test report and human-readable log reviewed | BLOCKED | No desktop Excel run is available |
| Production release | BLOCKED | Every desktop integration gate must pass |
| Linux-only workbook validation | SEPARATE FROM RELEASE | `--linux` exercises static checks and limited LibreOffice behavior on synthetic disposable workbooks. A pass does not verify Excel VBA, physical controls, or release readiness. |
| Hosted Linux validation workflow | CONFIGURED; HOSTED RESULT PENDING | Run `48110633741` is on Ubuntu, has been approved, and remains in progress or pending dependency setup; zero successful Linux jobs have been recorded as of the last API check. |
| Independent Python rule model | PASS LOCALLY; NOT COMPARED WITH EXCEL | `tests/donation_reference.py` and `tests/test_donation_rules.py`; compare expected results with a desktop run |
| CodeQL, Gitleaks, and Scorecard workflows | MIXED / NOT VERIFIED | On baseline `cca358f7b96961d35387f300712fa474fc0a2cec`, Gitleaks passed; CodeQL and Scorecard runs were `action_required`. Review successful completed runs on the target commit; `action_required` is not a pass. |
| Dependency review | PASS FOR PSUTIL UPDATE | PR workflow run `47742694625`, attempt 2, succeeded after the dependency graph was enabled; it reported no introduced high-or-higher vulnerabilities. Verify the check again on the target PR. |
| Actions workflow approval | OPERATOR ACTION MAY BE REQUIRED | Approve any target-commit runs awaiting approval and review their job results; an approval alone is not a pass. |

## Historical inventory

An earlier audit documented three campaign workbook versions: the current 5,000-row fixture has mock labels on every row; two older 162-row versions have no classification column. The current checkout is shallow, so this historical inventory was not refreshed from full history. Repository documentation records the older records as synthetic, but their provenance is not independently established. The prior limited cashier-field scan is not a complete privacy review. Owner confirmation and full-history review of workbook fields/metadata remain required; the tracked inventory also excludes deleted workflow artifacts, downloads, forks, and other external copies.

## Required desktop evidence record

The workflow artifact must include commit SHA, workflow run URL, Windows and Excel versions, runner name, UTC start/finish times, individual test outcomes, skipped tests and reasons, the machine-readable report, and human-readable log. Store the reviewed run URL and artifact location with the release record. Never fill these fields from assumptions.

## Release sequence

1. Approve pending GitHub Actions workflows; verify the dedicated runner labels, interactive session, activated desktop Excel, and test-only VBA project access. The self-hosted runner must support Node 24 actions. Do not change global macro security or Trust Center settings automatically.
2. Manually dispatch **Excel Integration Tests** against the target commit. Confirm only disposable workbook copies are used.
3. Review the report and log, including compile, button, identification/confirmation, invalid rows, repeats, source preservation, rollback, state restoration, and large-load outcomes.
4. Resolve every failure or skipped requirement and rerun. Approve production only when the evidence is complete and independently reviewed.
