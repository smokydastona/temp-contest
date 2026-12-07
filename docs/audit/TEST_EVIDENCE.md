# Test evidence

Audit date: 2026-12-05

## Implementation verification — 2026-12-07

On the implementation worktree based on `cca358f7b96961d35387f300712fa474fc0a2cec`, all **61 Python tests passed** in an isolated Python 3.12 environment using the declared dependencies. This includes 64 seeded property-style input sets, a deterministic 150-transaction-group differential fixture, synchronizer chunk-boundary round trips using oletools decompression, simulated atomic-replace failure, package metadata preservation, and OOXML static-indicator scanner tests.

The OOXML scanner passed on the checked-in control and campaign workbooks with no selected indicators. Its scope is limited and is not malware detection or a complete security audit. The 150-group workbook is prepared in the desktop oracle but has **not** been run in Excel. The existing Excel workflow remains `action_required` on the audited baseline commit, and the runner/ruleset configuration is not production-ready: the `Main` ruleset reports enforcement disabled. No P-code compilation, production workbook runtime, physical button acceptance, or release approval is claimed.

## Follow-up evidence, 2026-12-07

On `f82b4ac041bc0270414867e19a1b778fb4397fce`, 37 local Python tests passed with the updated dependency pins. GitHub Actions runs `47742748346` (workbook consistency), `47742748341` (CodeQL), `47742748425` (Gitleaks), and `47742748408` (Scorecard) completed successfully.

Historical settings/run observations in this section were refreshed on 2026-12-07: the `Main` ruleset now reports `enforcement: disabled`, and the default branch is unprotected. On baseline commit `cca358f7b96961d35387f300712fa474fc0a2cec`, Gitleaks succeeded but CodeQL, Scorecard, and workbook-consistency push runs were `action_required`. Those results are not passes. Runner-group settings remain owner-verification items, and no desktop Excel result is claimed.

## Local results

Environment: Linux, Python 3.12; dependencies installed in an isolated virtual environment from `tests/requirements-excel.txt`.

| Check | Result | Evidence / boundary |
|---|---|---|
| Baseline repository test suite before new tests | PASS, 9 tests | `python -m unittest discover -s tests -p 'test_*.py' -v`; includes ZIP/package structure, fixture, macro button metadata, source synchronization, and test-hook isolation. |
| Expanded repository suite after the Python reference model, static safeguards, and latest edits | PASS, 22 tests at initial audit; 24 on 2026-12-06 | Current verification: session `excel-fix-venv`, `python -m unittest discover -s tests -p 'test_*.py' -v`; 14 reference-model tests and 10 workbook-structure tests passed. |
| Embedded VBA extraction and synchronization | PASS | Exact source comparison after line-ending normalization; does not compile VBA or verify P-code. |
| Campaign workbook package/fixture checks | PASS | ZIP integrity, sheet list, blank summary, 5,000 synthetic data rows, 250 mock cashier IDs, mock classifications, and no external links. |
| Historical campaign workbook scan | POTENTIAL PROVENANCE GAP | Current 5,000-row fixture is mock-labelled. Two historical 162-row campaign snapshots have no explicit mock labels and 11 cashier-field values each; simple email/phone/name-like checks on that field returned no matches. This does not prove provenance or inspect external copies. |
| Workflow file syntax | PASS | `/tmp/temp-contest-tools/actionlint -no-color`; actionlint 1.7.7 completed without findings. This does not validate PowerShell script syntax. |
| Desktop Excel compilation/runtime | NOT RUN | No licensed desktop Excel in this environment. |
| Physical dashboard button | NOT RUN | Existing harness invokes the button's `OnAction` via `Application.Run`. |
| Windows runner workflow | NOT RUN | GitHub run `47478564380` awaits maintainer approval; it has zero jobs and no logs. |
| GitHub branch protection / Actions runner settings | SEE FOLLOW-UP | Main's active ruleset was subsequently inspected via the rulesets API; runner settings still returned HTTP 403. |
| GitHub secret scanning alerts | NOT VERIFIED | Alerts endpoint returned HTTP 403; this is not evidence of zero alerts. |
| CodeQL alerts | NOT AVAILABLE | API returned “no analysis found”. |

## Independent reference-model coverage

Final local verification, 2026-12-07: **36 Python tests passed** through the consolidated verifier. Static package/VBA/security checks passed. The unified `--all` report remains `NOT_VERIFIED` because this environment has no licensed Windows desktop Excel.

Follow-up verification, 2026-12-07: all **32 Python tests** passed after adding the agent-friendly CLI. An actual Linux invocation passed package/source checks, emitted JSON `status: not_run` with a Windows desktop Excel requirement, and exited 1. CLI desktop gating and failure-report tests are mocked unit tests, not Excel evidence. The Windows execution path, Office licensing probe, and process cleanup remain unverified in this environment.

Follow-up verification, 2026-12-07: the 30-test Python suite passed, including comparator extraction/mismatch/failure-report tests and disposable-workbook instrumentation checks. `actionlint -no-color` passed. Five synthetic oracle-comparison cases and a four-run desktop driver were added to the trusted Windows workflow, but have **not** run in Excel; local mocked-runner tests do not establish VBA execution. The comparator does not independently compute the fingerprint or verify physical button interaction.

Follow-up verification, 2026-12-06: after owner-approved exact duplicate-row rejection and explicit Excel-error signature handling, the synchronizer succeeded and all **24 Python tests** passed (14 reference-model and 10 workbook-structure tests). The full synthetic fixture was independently evaluated by the Python reference model: 5,000 rows, 5,000 qualifying/accepted lines, zero rejected/reviewed lines, 5,000 donations, 250 cashiers, $22,720.00 total, and 20 donations per cashier. The new desktop harness cases cover duplicate-group exclusion, blank-ID duplicate per-line counting, duplicate rows containing an Excel error in an ancillary column, repeated update, and correction. Those VBA cases were not executed because desktop Excel is unavailable. No compilation or runtime result is claimed.

The Python model calculates counts and dollar totals from immutable synthetic rows using `Decimal`, normalized description/cashier/transaction keys, and transaction-level invalidation. It has focused cases for repeated and blank transaction IDs, combined dollar values, exact duplicate-group rejection and correction, quantity independence, amount suffixes, round-ups, cashier whitespace/case/leading zeros, conflicting cashiers, invalid amount groups, malformed descriptions, empty input, deterministic repeat calculation, and reconciliation over seeded generated rows.

The reference model is independent from the VBA code structure. It is not an Excel emulator. No desktop output has been compared with it yet.

## Existing desktop harness evidence boundary

`tests/vba/DonationCounterIntegration.bas` contains cases for transaction grouping, blank IDs, conflicting cashiers, invalid amounts, cancellation, collisions, recovery, source values/formulas/number formats, repeated execution, missing/duplicate/wrong headers, a reordered cashier column, and exact 162/5k/10k/25k/50k synthetic loads. However:

- The workflow instruments a disposable test copy of the control workbook; it does not run the test hooks in the production artifact.
- The macro is invoked by `Application.Run`, not by a physical click.
- The broad VBA expected-value helper does not independently model transaction grouping.
- The restore-warning case is injected and does not make a real Excel application-setting assignment fail.
- The exact workload cases log timing and Excel memory observations, but they have not run in desktop Excel and do not establish approved performance budgets. Campaign copies remain unsaved to preserve source data, so generated workbook file sizes are not measured.
- No run report, timing, memory, workbook-size measurement, compile result, or physical-button record exists yet.

## Action run cause

The public page for `47478564380` explicitly reports that the workflow is **awaiting approval from a maintainer**. The REST API reports `conclusion: action_required`, `total_count: 0` jobs, and zero check runs; the run has no logs. The owner action is to approve the workflow run in GitHub Actions and then inspect the jobs and artifacts. The API access available here cannot establish the repository-wide approval policy that caused this run to require approval.
