# Release checklist and evidence

## Current release decision

**BLOCKED — NOT APPROVED FOR PRODUCTION RELEASE — DESKTOP EXCEL VERIFICATION OUTSTANDING.** This environment cannot launch licensed desktop Excel. No workflow run or reviewed desktop test report is available. Source inspection, package checks, runner API authorization failures, and documentation are not proof of integration success.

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
| Branch protection | CONFIGURATION VERIFIED | Active `Main` ruleset targets the default branch, requires a pull request and four checks, blocks deletion and force pushes, and has no bypass actors. Enforcement through an actual pull request remains to be verified. |
| Production VBA free of test hooks | STATIC CHECK PASSED; EXCEL NOT TESTED | Test-only instrumentation is built into a disposable copy; manually test the production artifact |
| Performance budgets and expanded collision tests | INCOMPLETE | Collision cases are present but unrun; agree a target workload and measurable thresholds, then test in desktop Excel |
| Test report and human-readable log reviewed | BLOCKED | No desktop Excel run is available |
| Production release | BLOCKED | Every desktop integration gate must pass |
| Independent Python rule model | PASS LOCALLY; NOT COMPARED WITH EXCEL | `tests/donation_reference.py` and `tests/test_donation_rules.py`; compare expected results with a desktop run |
| CodeQL, Gitleaks, and Scorecard workflows | PASS ON BASELINE COMMIT | GitHub Actions runs `47742748341`, `47742748425`, and `47742748408` succeeded on `f82b4ac041bc0270414867e19a1b778fb4397fce`; check the target release commit separately. |
| Dependency review | PASS FOR PSUTIL UPDATE | PR workflow run `47742694625`, attempt 2, succeeded after the dependency graph was enabled; it reported no introduced high-or-higher vulnerabilities. Verify the check again on the target PR. |
| Actions workflow approval | OPERATOR ACTION MAY BE REQUIRED | Approve any target-commit runs awaiting approval and review their job results; an approval alone is not a pass. |

## Historical inventory

The complete available `main` history contains three campaign workbook versions: the current 5,000-row fixture has mock labels on every row; the two older 162-row versions have no classification column. Repository documentation records those older records as synthetic, but the repository cannot independently establish that provenance. A local scan found no email-, phone-, or name-like matches in their cashier fields; this limited result is not a complete privacy review. Owner confirmation and review of all historical workbook fields/metadata remain required. The tracked historical file inventory does not cover deleted workflow artifacts, downloads, forks, or other external copies.

## Required desktop evidence record

The workflow artifact must include commit SHA, workflow run URL, Windows and Excel versions, runner name, UTC start/finish times, individual test outcomes, skipped tests and reasons, the machine-readable report, and human-readable log. Store the reviewed run URL and artifact location with the release record. Never fill these fields from assumptions.

## Release sequence

1. Approve pending GitHub Actions workflows; verify the dedicated runner labels, interactive session, activated desktop Excel, and test-only VBA project access. The self-hosted runner must support Node 24 actions. Do not change global macro security or Trust Center settings automatically.
2. Manually dispatch **Excel Integration Tests** against the target commit. Confirm only disposable workbook copies are used.
3. Review the report and log, including compile, button, identification/confirmation, invalid rows, repeats, source preservation, rollback, state restoration, and large-load outcomes.
4. Resolve every failure or skipped requirement and rerun. Approve production only when the evidence is complete and independently reviewed.
