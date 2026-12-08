# Testing

**Hard requirement:** The summary must display each cashier ID, the total number of donations for that cashier, and the total donation dollar value for that cashier. Desktop Excel tests must validate all three fields and transaction grouping before release.

The checked-in campaign workbook contains only mock data for testing: 5,000 synthetic transactions and 250 synthetic cashiers. Never use real employee or transaction data as a public test fixture.

## Local package checks

Install dependencies and run:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

The consolidated verifier also supports explicit modes:

```text
python tools/verify_repository.py --unit --workbook --vba --security
python tools/verify_repository.py --performance
python tools/verify_repository.py --all --json reports/verification.json --markdown reports/verification.md
```

The verifier emits explicit `PASS`, `FAIL`, and `NOT_VERIFIED` states. An `NOT_VERIFIED` desktop check makes `--all` nonzero; it is never converted into a pass.
The `--unit`, `--python-oracle`, and legacy `--oracle` options run the Python unit suite; none runs the desktop comparison. A skipped Python test yields `NOT_VERIFIED`, and an empty suite fails. The suite log is retained in the operating system's temporary directory, with its path in the JSON report. Reports identify whether the working tree was dirty when verification began; a commit SHA alone does not identify uncommitted changes.

### Linux validation

Install LibreOffice Calc and the Python dependencies above, then run:

```text
python -m tools.verify_repository --linux --json reports/validation-linux.json --markdown reports/validation-linux.md --test-log-dir reports
```

The Linux workflow uses hosted Ubuntu; it does not query runner settings or depend on a Windows runner. It retains the suite log alongside the reports. The check runs the Python, package, VBA-source and limited security checks, then uses a private temporary LibreOffice profile to recalculate a generated formula workbook and compare all cell values and worksheet names in a disposable copy of the synthetic campaign `.xlsx`. The copy must first pass the limited workbook risk-indicator scan. The original campaign file and `xl/vbaProject.bin` are hashed before and after the check. No production `.xlsm` or original campaign workbook is opened or saved by LibreOffice; formatting, macros, controls, and full Excel compatibility are not tested.

The Linux result describes only those checks. Missing LibreOffice yields `NOT_VERIFIED` and a nonzero exit; failures are not suppressed. Excel compilation, runtime integration and physical-button acceptance are separately recorded as `NOT_EXECUTED`, with `release_ready` false, even when Linux validation passes. `--linux` cannot be combined with release or desktop modes. `--all` continues to require desktop Excel and is not a Linux-only success.

These checks verify ZIP integrity, workbook sheet structure, the blank summary template, embedded VBA source, required output headings, button caption/action, and static safeguards against production source saving or shell execution. The package manifest records each member's SHA-256, compressed and uncompressed sizes, compression method, CRC, and selected ZIP metadata. Synchronizer tests use oletools' independent VBA decompressor at chunk boundaries and simulate an atomic-replace failure against a disposable workbook copy.

`tools/vba_integrity/verify_workbook_security.py` checks selected OOXML indicators: package integrity and paths, external relationships, hidden sheets, DDE/external formula indicators, macro sheets, embedded/ActiveX/custom XML parts, data connections, expected VBA-project presence, and email/key-like markers in XML and relationship parts. Matching values are redacted from findings. This is a narrow static indicator scan, not malware detection, a complete workbook security or privacy audit, reliable person-name detection, or proof of macro behavior. `tools/verify_repository.py --security` reports it separately from the heuristic readable-file secret-marker scan.

The local Python suite includes seeded generated cases that check row-order invariance, empty-row invariance, repeatability, input immutability, and count/line reconciliation. The desktop oracle now contains a deterministic generated workbook with 150 varied transaction groups in addition to the six focused fixtures. This remains a single generated differential dataset, not 150 independent Excel runs; neither the generated case nor the desktop suite has been executed in Excel in this environment.

## Desktop Excel integration

### Agent-friendly CLI

Use the existing Windows COM/Devkit infrastructure, not xlwings, via:

```text
python tools/run_integration_suite.py --devkit-root PATH_TO_CLEAN_DEVKIT_CHECKOUT --report-directory PATH_TO_NEW_REPORT_DIRECTORY
```

The Devkit checkout must be at `0e2270108cc5e8e917d3d21bb7b602a3f9c78ff2`. The CLI first runs repository tests, including embedded-source equality, and blocks desktop execution if the suite is empty, incomplete, or has skipped tests; refuses desktop execution outside Windows or when Excel is already running; checks an activated Office product; creates disposable synthetic copies; instruments only the control copy; runs the existing recovery harness and oracle comparator; and retains reports/logs. It emits JSON and exits nonzero on failure or `not_run`. Use a new report directory for each run. Desktop execution of this CLI remains unverified here.

The Devkit's watchdog has its own budgets; the CLI also bounds subprocess execution. A subprocess timeout alone does not guarantee Excel or its watchdog exited. On timeout, inspect the dedicated test account for retained processes and workbook locks before rerunning; never terminate another user's Excel session. This tool is not suitable for shared interactive desktops. It does not auto-configure Trust Center, save original workbooks, verify physical clicks, or prove production-artifact compilation. `DisplayAlerts=False` is not a substitute for the existing disposable-copy dialog suppression.

The manually dispatched **Excel Integration Tests** workflow requires a self-hosted Windows runner labeled `self-hosted`, `windows`, and `excel`, with licensed/activated desktop Excel and an interactive session. The runner must support Node 24 actions (runner version 2.327.1 or later). It verifies Excel COM startup and an activated Office license, creates disposable workbook copies, and records the commit SHA, workflow run URL, Windows/Excel versions and build, runner name/OS/architecture, and start/finish times.

The workflow includes a hosted preflight that rejects non-`main` dispatches before scheduling the self-hosted job. A workflow selected from another ref can itself be modified, so configure protected `main`, restricted dispatch permissions and a restricted runner group as independent enforcement. Use a dedicated Windows account and isolate it from unrelated documents; these settings have not been verified.

The VBA harness checks the button's `OnAction` and invokes that action using `Application.Run`; it does not physically click the button. It computes expected counts from the source sheet and covers dollar-suffixed and near-match descriptions, round-ups, numbered filenames and ambiguous matching workbooks; whitespace and cashier identity; missing cashier and invalid amounts; quantity handling; repeated execution; appended rows after gaps; corrections; missing, duplicate, wrong, and reordered headers; cancellation; unrelated summary collisions; staged failure/rollback; source-data preservation; exact synthetic loads of 162, 5,000, 10,000, 25,000, and 50,000 rows; nonblank-ID exact-duplicate group rejection; blank-ID exact duplicates remaining per-line donations; and duplicate rows containing an Excel error in another source column. The broad harness oracle does not independently model transaction grouping, and the workloads have not run in desktop Excel or established performance budgets. It logs elapsed time and Excel memory observations; workbook file sizes are not measured because campaign copies are never saved. Workbook copies are closed without saving.

The workflow builds an instrumented **disposable test workbook** from the production source using `scripts/build_test_workbook.py`. Its automatic confirmation, suppression of status dialogs while test controls are set, and failure injection exist only in that copy, not the production VBA. Status-cell assertions remain active; suppression prevents the pinned Devkit runner from treating normal message boxes as errors. Anchor mismatches fail the build. The restoration-warning case simulates a failed setting report; it does not cause a real Excel application-setting assignment to fail. The harness inspects the button's `OnAction` and invokes that macro with `Application.Run`; it does not physically click the button. Runtime tests of the instrumented build are not a substitute for opening/compiling the production artifact and manually testing its button.

The desktop workflow also runs `tests/excel_oracle.py`, which creates seven synthetic workbooks: six focused cases (single, no valid cashiers, grouped/blank IDs, exact duplicates, invalid rows, and Excel-error cells) plus a deterministic generated dataset containing 150 transaction groups. For each, the Devkit invokes the assigned action on an instrumented copy four times and saves a separate output copy. Python compares cashier counts and cent totals, grand totals, line counts, complete review records including reason text, and missing-cashier counts against `tests/donation_reference.py`; it checks summary reconciliation, ownership marker, source values/formulas, an unrelated-sheet marker, a stable fingerprint, and no leftover working/recovery sheets. `oracle-report.json` and `oracle.log` record individual outcomes and mismatches. These cases are prepared but **not yet run in desktop Excel**. The comparison does not independently recompute the fingerprint, verify production-workbook compilation, simulate physical clicks, or replace the separate injected-failure harness and manual acceptance tests. The generated workbook is one mixed dataset; it does not establish 150 separately executed differential scenarios.

The workflow retains the Devkit JSON report, human-readable log, oracle report/log, and run metadata as an artifact even on failure; if either desktop test does not produce a report, it records a machine-readable `not_run` outcome and reason. Review all artifacts. Do not run this workflow on untrusted pull requests or while a user has unsaved Excel work open. Configure **Trust access to the VBA project object model** only in the dedicated test environment if the harness requires it; do not disable macro security globally or modify Trust Center settings automatically.

CodeQL, Gitleaks, dependency review, and OpenSSF Scorecard workflows are configured separately. They do not replace workbook-specific testing or owner verification of runner restrictions. On `f82b4ac041bc0270414867e19a1b778fb4397fce`, CodeQL, Gitleaks, Scorecard, and workbook consistency completed successfully. Dependency-review run `47742694625`, attempt 2, passed for the psutil update after the dependency graph was enabled. Review the runs for the actual release commit and approve any that await approval.

The public-repository fork workflow policy is set to require approval only for first-time contributors who are new to GitHub. This is a gate for fork pull requests; it does not apply to pull requests from branches in this repository or restart runs that were already awaiting approval.

The `Retry trusted checks` workflow is intended to retry first-attempt `action_required` runs for four allowlisted hosted PR checks and the associated workbook push check, using a token with Actions write access. It only permits current, owner-authored same-repository PRs targeting `main`; it excludes changes to workflow or local-action files and refuses changed allowlisted workflow fingerprints. It never retries the desktop Excel workflow. It runs trusted default-branch code, not code checked out from the PR, and does not use `PR_AUTOMATION_TOKEN`. Held runs did not emit a `workflow_run` event in a live probe, so a scheduled scan also looks for recent eligible runs every five minutes; GitHub may delay scheduled jobs. The scan and automatic retries must still be verified on GitHub. They are not evidence that checks or desktop tests passed.

### Manual button acceptance

On the supported Windows/Excel version and an isolated runner, use disposable synthetic workbook copies. Record the commit SHA, Windows version, Excel version and build, macro-security settings, operator, date, and results. Open both workbooks in the same Excel session, verify the dashboard button is visible and usable at the normal window size, and physically click it. Verify the expected security prompt or policy, full-path confirmation, update, output, and cancellation behavior. Review the result without saving the source, then record pass/fail and attach the evidence to the release record. This test remains outstanding.

## Evidence boundary

Local package tests establish structural facts only. A passing static test is not evidence that VBA compiles or that functional, preservation, dialog, rollback, performance, or failure-recovery behavior works. This environment has no desktop Excel; no successful integration run or reviewed report is available. See `docs/RELEASE_CHECKLIST.md`.

## VBA source module

`Foodbank_Donation_Counter.bas` is authoritative. After changing it, run `python scripts/sync_embedded_vba.py`, then rerun the local package tests. The synchronizer rejects corrupt ZIPs and duplicate member names before modifying the workbook. It preserves unrelated package parts and button assignment but does not compile VBA or validate P-code.
