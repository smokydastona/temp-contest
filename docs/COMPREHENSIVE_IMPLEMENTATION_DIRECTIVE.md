# Comprehensive implementation directive — Foodbank Donation Counter

**Purpose:** Govern a reliability-first, regression-resistant upgrade of the existing Excel/VBA application. This directive turns the comprehensive assessment into an executable audit, remediation, verification, and release process. It is not evidence that the work has been completed or that the workbook is production-ready.

**Current release posture:** Production approval remains blocked until all mandatory gates in this directive have fresh, reviewed evidence. Python tests, package checks, source synchronization, and GitHub workflow configuration are not substitutes for compiling and exercising the production workbook in licensed desktop Excel.

## 1. Authority, scope, and invariants

Apply this directive to the current repository and its future production changes. At the start of each implementation program, record the exact base commit and refresh all audit results. Existing audit, evidence, and release documents are useful inputs, but their dates, branches, run IDs, and findings must not be presented as current without verification.

This work upgrades the existing Excel/VBA application. It does not authorize replacing it with a web service, regenerating or approximating the production workbook, changing donation semantics, redesigning the user experience, or relaxing an existing safety control. Keep changes small, reviewable, and sequenced by the phases below. Obtain explicit owner approval before any proposed requirement or behavior change.

The following are release-blocking invariants:

1. Preserve the Excel/VBA application, current operating procedure, workbook layout, dashboard button's intended behavior, and existing safeguards.
2. Keep `Foodbank_Donation_Counter.bas` at the repository root as the sole authoritative production module. It must match the `.xlsm` embedded source except line endings. After a VBA edit, run `python scripts/sync_embedded_vba.py`, then `python -m unittest discover -s tests -p "test_*.py" -v`.
3. Keep the summary contract: cashier ID, donation count, and donation dollar total for each cashier.
4. Preserve transaction semantics: distinct qualifying lines with the same nonblank transaction ID combine amounts and count once; exact duplicate qualifying source rows invalidate that entire group for review; blank transaction IDs count per qualifying line.
5. Never automatically save or modify original campaign data. Use synthetic, disposable workbook copies for testing. Do not use openpyxl or pandas to save production `.xlsm` files.
6. Never add test hooks or test instrumentation to production VBA. Build test instrumentation only into disposable control copies.
7. Do not claim desktop compilation, runtime correctness, physical-button acceptance, recovery behavior, or release readiness without the corresponding evidence.
8. Never treat missing, skipped, empty, unapproved, or `not_run` checks as passes. Record each as `NOT_VERIFIED`, `BLOCKED`, or `FAIL` as appropriate.
9. Do not rewrite repository history, publish campaign data, alter Trust Center or macro-security settings automatically, or run untrusted pull-request code on a privileged Excel runner.

These invariants take precedence over optimization, coverage targets, tool selection, and schedule.

## 2. Required execution model

Execute phases in order. A phase may be marked complete only after its deliverables are reviewed and its exit criteria are met. Record prerequisites and decisions; do not skip a failed gate by changing documentation or downgrading the requirement. If a necessary owner-controlled action or desktop resource is unavailable, stop the dependent work, mark it blocked, and state exactly what evidence or authorization is missing.

Each implementation change must identify:

- The requirement and gap IDs it addresses.
- The expected behavior before and after the change.
- Affected production, test, workflow, and documentation files.
- The risk to workbook contents, VBA synchronization, business rules, and user operation.
- The exact synthetic tests and independent checks that will prove the change.
- Rollback or recovery expectations where applicable.

Use the repository's existing tests, synchronizer, integration CLI, Devkit, and workflows where they meet the requirement. Add dependencies or tooling only when a specific gap demonstrates the need. Do not add a framework merely because it appears in the assessment.

## 3. Phase 0 — Initial repository audit and baseline

Before remediation, perform a fresh audit at a recorded commit. Inspect the complete tracked repository, relevant history, all branches and pull requests, releases and tags, workbook packages, authoritative and embedded VBA, synchronizer, tests, fixtures, workflows, scripts, documentation, and available GitHub settings. Distinguish facts verified locally from settings or evidence inaccessible to the current identity. Never interpret an API permission error as evidence that a setting is absent or correct.

### Audit work

- Inventory production artifacts, test-only artifacts, data fixtures, generated files, and their roles. Record SHA-256 for the control workbook, campaign fixture, and authoritative VBA source without exposing source data.
- Verify authoritative VBA extraction and synchronization; identify module count, button assignment, package integrity, and known limits of source extraction. Explicitly distinguish synchronized source from compiled P-code.
- Run the repository's prescribed Python suite from declared dependencies. Record command, interpreter/dependency versions, test count, skipped tests, exit code, and complete machine-readable output. Verify the synchronizer without saving a production workbook through general-purpose spreadsheet libraries.
- Inventory existing test coverage against the documented counting rules, output contract, failure paths, publication/recovery stages, workbook-preservation properties, and security/release gates. Identify tests that are mocked, static-only, test-copy-only, or actually run in Excel.
- Review every Actions workflow for triggers, permissions, action pinning, secrets, self-hosted runner usage, fork/untrusted-code paths, schedules, retry behavior, artifacts, and the difference between configured checks and successful runs.
- Inspect relevant branch/ruleset, environment, runner-group, Actions approval, and security settings only through authorized sources. Record inaccessible settings as `NOT_VERIFIED`, not as secure or misconfigured.
- Review repository history and all workbook fields, metadata, hidden content, and generated artifacts for privacy/provenance risks. Do not reproduce potentially sensitive values in the report. Do not rewrite history.
- Record outstanding issues, open PRs, branch divergence, releases/tags, known owner decisions, and the exact boundary of work authorized by this directive.

### Baseline deliverables and exit criteria

Produce a commit-pinned inventory and baseline report with:

- Repository commit and worktree state.
- Artifact inventory and hashes.
- Test and workflow results separated into local, hosted CI, and desktop Excel evidence.
- A list of user-visible and data-processing behaviors that must not change.
- A coverage map from requirements to implementation, tests, evidence, and owner-controlled settings.
- A documented list of audit limitations, unverified claims, and dependencies.

The audit is complete only when findings are evidence-backed and each unverified area is explicit. Do not start behavior-changing remediation until the owner has reviewed the baseline and any ambiguous requirements.

## 4. Phase 1 — Complete gap and risk analysis

Maintain a gap register with stable IDs. For each gap record severity, evidence, impact, affected files/settings, owner, prerequisites, proposed correction, independent verification, state, and closure evidence. Separate confirmed defects from potential risks and external/owner-controlled blockers. Do not duplicate existing audit documents with conflicting status; link them and update only the canonical register selected by the owner.

The assessment requires, at minimum, analysis and disposition of these areas:

| Area | Required gap analysis |
|---|---|
| Production correctness | Excel compilation and execution, physical dashboard-button acceptance, user prompts and cancellation, source selection, full output contract, repeated execution, and production-artifact behavior. |
| Publication and recovery | Staged-output validation, last-known-good summary, backup/commit/verification boundaries, rollback failure, incomplete prior run, cleanup failure, reentrancy, cancellation, and application-state restoration. |
| Source identification and input | Original/numbered/multiple matching files, unsaved/read-only/protected/corrupt workbooks, sheet/header anomalies, hidden sheets, large ranges, error-valued cells, and ambiguous candidates. |
| Reconciliation and idempotency | Identified/accepted/rejected lines, unique transactions, cashier totals, grand total, review totals, integer-cent safety, unchanged-input repeatability, corrections, additions, and duplicate removal. |
| Independent verification | Oracle independence, synthetic generation, differential execution against real Excel, property testing, failure injection, golden cases, and measurable requirement coverage. |
| Workbook integrity | Structural before/after preservation, package-member changes, relationships, VBA, formulas, formatting, named ranges, shapes, controls, hidden/protected states, and external references. |
| VBA synchronizer | Atomicity, source validation, module identity, compound-file/stream resizing, compression round trips, allocation/corruption cases, unrelated-part preservation, and distinct source/P-code/Excel verification claims. |
| Automation and supply chain | Required PR/main/scheduled/manual checks, workflow validation, runner trust boundaries, dependency and security scans, retry budgets/backoff/rate limits, artifact retention, and honest status reporting. |
| Security and privacy | Repository permissions, runner isolation, untrusted PR exclusion, workbook package scan, macro integrity, secret/data scanning, historical fixture provenance, and owner-only settings. |
| Performance and maintainability | Workload/environment baselines, time/memory/package-size scope, code boundaries, documentation authority, type/lint tooling value, and release provenance. |
| Release readiness | Complete mandatory gate list, checksums, tested-commit identity, artifact contents, approvals, reproducibility, and final report ownership. |

Prioritize by safety impact and prerequisite dependencies, not by ease or visible test count. Any proposed acceptance target (such as scenario count, performance threshold, code coverage, or retry limit) must have a rationale and be agreed before it becomes a release gate. The assessment's targets are goals to evaluate, not evidence that existing implementation meets them.

## 5. Phased implementation roadmap

### Phase 2 — VBA integrity and workbook preservation

Strengthen `scripts/sync_embedded_vba.py` and its tests only against verified gaps. Evaluate preflight package/source validation, encoding and module identity, exact extraction/comparison, safe stream resizing, post-write extraction, compound-file and ZIP validation, unrelated package-member manifests, and atomic replacement. Never replace the destination until all post-write checks succeed.

Add focused synthetic adversarial tests for empty/short/large source, compression chunk boundaries, stream growth/shrinkage, free-sector and FAT/DIFAT capacity, invalid/cyclic chains, corrupt directory entries, ambiguous module matches, unsupported versions, interrupted writes, and preservation of unrelated members. Use an independent decompression or package-inspection implementation where practical. Do not claim a case is covered just because a malformed file is rejected by a generic exception.

Report separate results for source synchronization, ZIP/package integrity, compound-file/project integrity, P-code consistency, Excel compilation, runtime, and workbook preservation. The synchronizer cannot establish P-code regeneration or Excel compilation.

**Exit:** Atomicity and preservation invariants have explicit tests; failure cannot leave a partial production workbook; source/workbook equality passes; all unrelated package changes are explained and approved.

### Phase 3 — Independent testing and differential verification

Keep the Python reference model independent from VBA implementation and harness intermediates. Specify and independently test donation identification, description normalization, transaction grouping, exact duplicate handling, cashier normalization, amount/cents handling, invalid groups, review categorization, aggregation, and reconciliation.

Expand deterministic fixtures with fixed seeds, schema/version, row counts, expected donation/cashier/grand/review totals, and checksums. Evaluate Hypothesis or an equivalent generator only if it materially adds reproducible, useful coverage. Test the stated properties: row-order invariance, repeatability, unrelated-row invariance, cashier-to-grand-total reconciliation, invalid-group exclusion, blank-ID per-line counting, exact duplicate semantics, normalization rules, and input immutability.

Run identical synthetic cases through the Python oracle and actual VBA in licensed desktop Excel. Compare all cashier IDs/counts/cents, grand totals, accepted/rejected lines, complete review records and reasons, transaction results, and source preservation. Retain minimized reproducible failures and machine-readable PASS/FAIL/NOT_VERIFIED results. Never report mocked runners or model-to-model tests as Excel differential verification.

**Exit:** Every documented counting rule maps to independent tests; desktop results have been run and reviewed for the agreed minimum scenario set; all deviations are explained and resolved. Proposed numerical coverage targets require an auditable coverage matrix, not a raw percentage alone.

### Phase 4 — Reliability, publication, and recovery

Trace and test the current working-sheet/recovery-sheet mechanism before redesigning it. Introduce explicit transaction states only where they clarify and strengthen current behavior. A staged replacement must be validated before publishing; the last known-good summary and recovery copy must not be destroyed until commit verification succeeds. Define truthful behavior for rollback failure, cleanup failure, interrupted execution, next-run recovery, cancellation, and application-state restoration failure. Prevent concurrent or reentrant execution with a mechanism compatible with the current workbook and user operation.

Add disposable-copy failure injection at every publication boundary and a recovery matrix specifying expected source, summary, staging, backup, recovery, and Excel settings after each injected failure. Never inject test hooks into production. Test workbook candidate selection and all relevant source/header/data edge cases from the gap register.

Use integer cents internally only if a verified design preserves current monetary outputs and the existing documented rules; prove equivalence before adopting it. Never silently reinterpret amounts or change expected results.

**Exit:** Each critical state transition and recovery path has a focused test and desktop evidence where Excel behavior is essential; repeated/corrected/added/removed records produce stable expected results; original campaign data remains unchanged.

### Phase 5 — Security, privacy, and runner controls

Review GitHub automation permissions, immutable action references, secrets, fork workflows, default-branch rules, environments, runner groups, and retry workflows. Verify runner restrictions in an authorized owner context. A branch/ref check inside workflow code is not an adequate boundary for a privileged self-hosted runner.

Require a dedicated isolated Windows account and repository-restricted runner group. Prohibit untrusted pull-request execution on the privileged Excel runner. Use synthetic disposable copies, restricted network/filesystem access as appropriate, regular patching, bounded job workspaces, and cleanup. Do not alter global macro security or Trust Center settings automatically.

Add workbook package inspection only with explicit allowlists for legitimate existing components. Evaluate external relationships/connections, OLE/embedded files, macro sheets, defined names, hidden/very-hidden sheets, hyperlinks, DDE-like formulas, ActiveX, custom XML, unexpected VBA modules/event handlers/references, and suspicious file/network/process behavior. Verify that scans neither miss known test fixtures nor falsely claim exhaustive malware detection.

Complete a privacy/provenance review of current and historical workbook fields, metadata, hidden content, repository history, and release artifacts. Use synthetic markers and prepublication scanning. Preserve history unless separately authorized. Record owner decisions and limitations without copying sensitive content into reports.

**Exit:** Security claims are backed by successful scan artifacts and authorized configuration evidence. Inaccessible settings, unreviewed alerts, and historical provenance uncertainty remain blockers where applicable.

### Phase 6 — CI, reports, and release provenance

Map every mandatory gate to a deterministic local or hosted workflow stage. Validate workflow syntax and permissions. Require relevant pull-request and main-branch checks, scheduled comprehensive verification, and manual desktop execution where appropriate. Keep the licensed Excel environment deterministic and isolated; use version matrices only where they provide meaningful compatibility evidence.

Improve trusted-check retries with a documented allowlist, finite attempt budget, exponential backoff, per-workflow/commit duplicate prevention, stale-run rejection, rate-limit handling, changed-workflow protection, and an auditable decision log. Distinguish transient infrastructure failures from test failures. Do not retry or report a blocked/failed functional test as a pass.

Produce one machine-readable and human-readable verification report per verification run. Include repository commit and dirty state, workbook/source/embedded hashes, environment and dependency versions, suite counts, Excel outcomes, oracle comparisons, preservation/security/performance results, workflow links, artifact locations, skipped checks and reasons, and the final status. Reports must bind to the exact commit/artifacts tested.

Create release packaging only after all mandatory gates pass. Include the approved `.xlsm`, authoritative `.bas`, user guide, changelog, checksums, provenance manifest, and reviewed evidence. Do not publish a release solely because Python tests or package checks pass.

**Exit:** Required checks are visibly enforced for the target branch/PR; retry behavior is bounded; reports reject empty/skipped suites; release artifact checksums and manifest match the verified commit and exact workbook.

### Phase 7 — Performance and maintainability

First establish repeatable synthetic baselines for the existing workload sizes (including 162, 5k, 10k, 25k, and 50k rows) and any owner-approved larger workloads. Record Excel/Windows version, hardware/runner, elapsed time, memory where reliable, processing/publication time, synchronizer time, and package size only when measured without violating source immutability. Set budgets after measuring a representative baseline; do not invent thresholds.

Optimize only measured bottlenecks. Preserve bulk array/dictionary processing and application-state restoration safeguards. Profile synchronizer compression/allocation separately; keep custom compression unless a replacement passes independent round-trip, compatibility, preservation, and regression tests.

Consolidate documentation only after identifying the authoritative home for each requirement. Use smaller testable functions, annotations, structured diagnostics, and lint/type tools only where they improve verified maintainability. Do not split production VBA into multiple modules simply for appearance or create contradictory copies of counting rules.

**Exit:** Any optimization has before/after measurements and exact output equivalence; documentation has one clear source of truth per subject; no scope is justified by unmeasured speed or cosmetic refactoring.

### Phase 8 — Final production acceptance and release decision

On the supported, licensed, activated Windows desktop Excel environment and dedicated isolated account:

1. Verify the exact target commit and hashes of the production control workbook, campaign fixture, and authoritative VBA source.
2. Run the required package/source/Python preflight and the pinned-commit Devkit via `tools/run_integration_suite.py`. Inspect its JSON, exit code, logs, retained reports, and individual tests. `not_run`, skipped, failed, empty, or `action_required` outcomes are not success.
3. Compile/open the production artifact separately from instrumented disposable test copies. Record Excel and Windows versions and build.
4. Complete physical dashboard-button acceptance using the normal UI, including prompt, cancellation, output, and repeat behavior. `Application.Run` is not a physical click.
5. Review differential oracle results, recovery/failure-injection evidence, source/workbook preservation, security scans, runner isolation, and performance results.
6. Verify all authorized GitHub rules, permissions, runner restrictions, approvals, required checks, artifact retention, and release protections. Record inaccessible settings as blockers.
7. Generate and independently verify release checksums and provenance manifest. Obtain owner approval for residual risks and the final release decision.

**Exit:** All mandatory requirements are PASS with evidence tied to the exact production commit and workbook. If any gate is not run, blocked, skipped, unapproved, ambiguous, or failed, the decision is **BLOCKED / NOT APPROVED FOR PRODUCTION**.

## 6. Independent cross-verification and zero-regression safeguards

For each critical requirement, use at least two meaningfully independent forms of evidence where feasible. Repeating the same implementation or calling two wrappers around the same calculation is not independent verification.

| Claim | Primary evidence | Independent cross-check |
|---|---|---|
| Standalone and embedded VBA match | Synchronizer extraction/comparison | Separate test extraction/package verifier and CI check |
| Unrelated workbook content preserved | Pre/post package-member manifest | Disposable workbook structural snapshot and Excel-side source checks |
| Counting and totals correct | Production VBA on synthetic inputs in desktop Excel | Independent Python oracle recomputation |
| Review behavior correct | Extracted complete review records | Oracle expected records, including reasons and transaction grouping |
| Recovery is safe | Injected failures in disposable copies | Reopen/re-run recovery scenario and verify staged/backup/source states |
| Macro compiles and runs | Target Excel compile/runtime record | Independent reviewer inspects retained logs/report and exact artifact hashes |
| Dashboard button works | Physical click on production workbook | Manual acceptance record with artifact/version/environment details |
| Runner is isolated | Dedicated-account and runner-group evidence | Authorized settings review and workflow trust-boundary inspection |
| Release artifact is the tested artifact | Commit and SHA-256 manifest | Independent checksum recomputation and manifest review |

Zero-regression rules:

- Capture the baseline before code changes; retain golden synthetic inputs and expected results.
- Make one bounded change per reviewable unit. Do not combine rule changes, workbook redesign, broad refactors, and infrastructure migrations.
- Require focused tests that fail before the fix, full relevant repository tests, synchronization after every production VBA edit, and exact workbook/package preservation checks.
- Compare all contract fields, not just grand totals. Include reviews, reasons, source immutability, button assignment, and ownership/recovery metadata where relevant.
- Use only synthetic disposable inputs. Tests must not save or mutate original campaign data.
- Before accepting a behavior change, require explicit owner approval and update the requirements, tests, user documentation, and traceability together.
- Keep pre-existing unrelated work intact. Never reset history or bypass a failing required check to obtain a green status.
- Re-run affected independent checks after a failed first attempt or after any follow-up edit. A passing earlier commit does not validate a changed commit or artifact.

## 7. Evidence status vocabulary

Every gap and report row must use exactly one clear state:

- **PASS:** Required procedure completed on the identified commit/artifact; evidence reviewed and meets its acceptance criteria.
- **FAIL:** Procedure executed and acceptance criteria were not met.
- **NOT_VERIFIED:** Evidence is absent, incomplete, unreviewed, stale, or not independent enough.
- **BLOCKED:** A named prerequisite, authorization, environment, or owner decision prevents execution.
- **NOT_APPLICABLE:** The requirement does not apply, with a specific rationale and reviewer approval.

Do not use “implemented,” “configured,” “workflow exists,” “check appears green,” or “package passes” as synonyms for runtime verification or release approval.

## 8. Required final production-readiness report

At the end of the program, publish a report tied to one immutable commit and one exact artifact set. It must include:

- Executive decision: **APPROVED** or **BLOCKED / NOT APPROVED**, with rationale.
- Repository commit, worktree status, release tag if any, and hashes for `.xlsm`, `.bas`, fixtures, and package assets.
- Audit scope/date, inspected branches/history/workflows/settings, limitations, and evidence links.
- Complete gap register with IDs, severity, owner, status, corrective action, and closure evidence.
- Requirements-to-implementation-to-test-to-evidence traceability.
- Python suite totals, failures/skips, synchronizer and package-preservation results.
- Separate source-sync, package, compound-file/project, P-code, Excel compilation, runtime, physical-button, differential-oracle, recovery, workbook-preservation, security, and performance results.
- Exact Windows/Excel/runner identity, workflow run, reports/logs/artifact references, start/end timestamps, and approvals for desktop execution.
- Every unrun/skipped/blocked check and owner action; no blank fields disguised as pass.
- Residual risks, accepted deviations, privacy/provenance outcome, reproducibility instructions, and rollback/recovery instructions.
- Final artifact checksum verification and explicit statement that the released artifact is the one actually tested.

The report is not complete if a mandatory gate lacks evidence. In that case the release decision must remain blocked.

## 9. Current evidence boundary

Repository audit, test evidence, production gap analysis, requirements, testing instructions, and release checklist documents contain useful historical findings. Refresh them during Phase 0 and reconcile inconsistencies against the current tree. The repository's own documentation records that desktop execution, production-artifact compilation, physical-button acceptance, and owner-controlled runner/security settings have outstanding evidence. This directive does not close those gaps.

Desktop execution requires licensed, activated Windows desktop Excel and a dedicated isolated interactive account. Linux, phones, Excel Online, and macOS are not supported for the Windows COM integration harness. Use `tests/requirements-excel.txt`, the Devkit pinned by `.github/workflows/excel-integration.yml`, and the repository's documented integration CLI. Follow its output and retained evidence; an outer timeout is not proof Excel exited.

**No production release is authorized by this directive alone.** Authorization requires completion of all phases and the final evidence-backed decision above.
