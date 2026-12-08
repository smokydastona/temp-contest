# Production gap analysis

Audit date: 2026-12-05

Decision: **NOT APPROVED FOR PRODUCTION**

| ID | Severity | Confirmed gap or potential risk | Evidence / affected files | Correction required | Verification evidence |
|---|---|---|---|---|---|
| GAP-001 | P0 | Production VBA has not been compiled or executed in licensed desktop Excel. | `.xlsm`, `.bas`, `docs/RELEASE_CHECKLIST.md`; no reviewed Excel run/artifact is available. | Run Excel preflight and integration suite on the dedicated Windows runner; perform manual acceptance using the production workbook. | Successful compile/runtime report, logs, metadata, artifact review, and recorded physical button test. |
| GAP-002 | P1 | Automated Excel integration run `47478564380` and recent sibling runs are awaiting maintainer approval; zero jobs executed. | Public run page says “awaiting approval”; REST API reports `action_required`, zero check runs/jobs, and no logs. | Maintainer approves the run through GitHub Actions, then reviews its output. | Run has jobs and completed reports; no longer pending approval. |
| GAP-003 | P1 | Production workbook runtime and test instrumentation are not the same artifact: the workflow instruments a disposable `*-test.xlsm` copy and runs the harness through `Application.Run`. | `.github/workflows/excel-integration.yml`, `scripts/build_test_workbook.py`, `tests/vba/DonationCounterIntegration.bas`. | Keep injected failure/confirmation hooks out of production; add or complete a production-artifact compile/open check and retain a manual physical-button acceptance record. | Production `.xlsm` opens/compiles in target Excel; separate evidence identifies the test copy and manual production test. |
| GAP-004 | P1 | Desktop output has not been compared with the independent Python oracle. The broad VBA expected-value helper does not model transaction grouping. | `tests/vba/DonationCounterIntegration.bas`, `tests/donation_reference.py`, and the new `tests/excel_oracle.py` comparator. | Run and review the new synthetic-case comparison on the trusted desktop runner; expand cases as required. | Successful Excel report comparing counts, totals, and review rows for grouped, duplicate, error-valued, and invalid data. |
| GAP-005 | P1 | The test harness calls the action assigned to the button with `Application.Run`; it does not physically click the button. | `RunUpdate` in `tests/vba/DonationCounterIntegration.bas`; `docs/TESTING.md`. | Complete a manual acceptance test using the normal dashboard UI, or introduce reliable and reviewable UI automation. | Recorded pass/fail for the physical click, prompt, update, and cancellation using the production artifact. |
| GAP-006 | P1 | Self-hosted runner trust/isolation and runner-group authorization are not verifiable through the available GitHub API. A branch-local ref guard is not a security boundary. | `.github/workflows/excel-integration.yml`; repository settings endpoints return HTTP 403. | Restrict the runner group and access to trusted repository/branch workflows; use a dedicated isolated Windows account and runner version compatible with Node 24 actions. | Owner supplies settings evidence and confirms no untrusted pull-request code can execute on the runner. |
| GAP-007 | P1 potential | Public history contains campaign snapshots with 162 transaction rows but no explicit mock markers. No personal-data match was found in the cashier column using simple email/phone/name-like checks; that is not proof of provenance or a complete privacy audit. | Historical blobs in commits `2c03942` and `11b2437`; repository documentation asserts synthetic data. | Owner confirms provenance and reviews all historical workbook fields/metadata before release. Do not rewrite history without separate approval. | Dated owner confirmation and a complete local privacy scan report without exposing data. |
| GAP-008 | P2 | Branch protection and repository Actions policy are unverified; settings API calls returned HTTP 403. Secret-scanning alerts are likewise inaccessible, and CodeQL has no analysis yet. | GitHub branch-protection, Actions-permissions, and secret-alert endpoints; no code-scanning analysis found. | Owner configures required checks/reviews, protected `main`, restricted runners, and available security settings. Approve current workflow runs. | Authorized settings evidence and successful required-check/security-scan runs. |
| GAP-009 | P2 | Performance evidence is incomplete. The harness now creates exact 162, 5k, 10k, 25k, and 50k-row workloads and logs timing/memory, but has not run in desktop Excel. No thresholds are approved, and workbook file sizes are not measured because the source copies are not saved. | `TestLargeLoads` in `tests/vba/DonationCounterIntegration.bas`; no Excel report. | Run the exact synthetic workloads and record environment, timings, memory where practical, and correctness. Explain the file-size limitation; set budgets before using measurements as release gates. | Reviewed report for every workload with no guessed thresholds and documented environment/limitations. |
| GAP-010 | P2 | No versioned release, tag, checksums, or reproducible user-facing package exists. | No GitHub releases/tags; `docs/RELEASE_CHECKLIST.md`. | Produce a versioned package only after P0/P1 gates pass. | Verify included `.xlsm`, `.bas`, user guide, changelog, checksums, and release evidence against one commit. |
| GAP-011 | P2 | Ahead branch `implementation/audit-remediation` adds rejection of exact duplicate donation rows, which conflicts with the current repeated-ID amount-combination rule. | Branch commits `5734cd5`, `787753a`; `Foodbank_Donation_Counter.bas` differs from `main`. | Do not merge this rule without explicit owner approval and a written requirement decision. | Reviewed pull request and tests for the approved duplicate-row semantics. |

## Completed local remediation

- On 2026-12-06 the owner approved exact duplicate-row rejection, resolving the rule-decision portion of GAP-011. The production macro now excludes the affected donation group for review; distinct lines still combine. The ahead branch remains unmerged.
- Added an independent, pure-Python model for normalized descriptions, amount validation, cashier identity, transaction grouping, invalid groups, and reconciliation.
- Added focused deterministic and seeded generated tests. These operate only on synthetic values and do not claim to execute VBA.
- Added CodeQL, Gitleaks, dependency-review, Scorecard, and Dependabot configuration with immutable action references and bounded token permissions.
- Added contributor/security/support guidance and issue/pull-request templates that prohibit real campaign data and scope changes without approval.
- Updated the Excel workflow's core action pins and made it emit machine-readable and human-readable fallback reports when desktop execution does not produce them.

## Required owner actions

1. Approve the pending Actions workflows in GitHub and inspect the run logs/artifacts.
2. Verify branch protection/rulesets and Actions runner-group restrictions from an authorized settings context.
3. Confirm historical workbook provenance and approve a privacy review.
4. Provide licensed desktop Excel and the isolated Windows runner, then complete automated and manual acceptance.

Until these are complete, the production release decision remains blocked.

## Follow-up: 2026-12-07

- Corrected a source-level overlap between the review table and campaign-count panel when fewer than five cashiers are counted. The layout change and existing-summary compatibility still require desktop Excel verification.
- The disposable desktop oracle now compares complete review records and exact reasons, and includes a no-valid-cashier case. Six cases are defined; neither the requested 150 deterministic scenarios nor generated desktop differential tests have been completed.
- The desktop CLI and workflow now reject skipped or empty Python preflight suites. These changes do not establish desktop execution, production compilation, physical-button acceptance, rollback coverage, or runner isolation.
- Independent fingerprint recomputation, comprehensive failure injection and mutation testing, synchronization edge cases and manifests, real Excel benchmarks, release packaging, historical-data provenance, and owner-controlled GitHub protections remain outstanding. Existing checks and scanner configuration are not evidence that these gates passed.

## Implementation follow-up — 2026-12-07

Audit snapshot: baseline commit `cca358f7b96961d35387f300712fa474fc0a2cec`. The checkout is shallow; full-history review is not complete. Only `main` exists remotely; no PR is open; six PRs are merged, the disposable retry probe PR is closed unmerged, and no tags/releases are present.

### Completed repository-verifiable work

- Added seeded property-style Python cases covering 64 generated inputs for row-order invariance, blank-row invariance, input immutability, and count/line reconciliation.
- Added one deterministic desktop differential fixture containing 150 varied transaction groups. It is wired into the existing Excel oracle suite but has **not** been executed in desktop Excel; it is not 150 separate Excel executions.
- Expanded synchronizer regression checks with independent `oletools` decompression round trips at VBA chunk boundaries and simulated atomic-replace failure. The original workbook bytes remain intact when replacement fails.
- Expanded ZIP manifests to record member hashes, sizes, compression method, CRC, timestamps, and selected metadata.
- Added a limited OOXML risk-indicator scan for external relationships, hidden sheets, DDE/external formula indicators, macro sheets, embedded/ActiveX/custom XML parts, connections, unsafe paths, VBA-project presence, and email/key-like package content. Matches are redacted. This is not malware detection, reliable name detection, or a complete security/privacy audit.
- Extended verifier reports with control workbook, fixture, authoritative/normalized embedded VBA source, and VBA-project hashes; reports explicitly state P-code is not verified.
- The expanded Python suite passes locally with declared dependencies. The release checker remains `NOT_VERIFIED` until the checks are rerun on a clean committed tree and the desktop gates are completed.

### Remaining blockers and uncompleted scope

- **P0:** Licensed desktop Excel production-artifact compilation/runtime and physical-button acceptance are still outstanding. Linux cannot execute the Windows COM harness.
- **P1:** The desktop oracle, including the 150-group generated case, has not run. Failure injection does not yet cover every real Excel publication boundary or rollback failure; workbook fingerprints are not independently recomputed.
- **P1:** Full adversarial compound-file coverage (FAT/DIFAT limits, corrupt/cyclic chains, multiple module matches, unsupported versions) is incomplete. Only focused compression, replacement failure, package metadata, and existing resize checks have been added.
- **P1:** Runner-group isolation and privileged account settings require authorized owner verification. The GitHub `Main` ruleset was observed with enforcement disabled; enable/verify protections and required checks in the owner context.
- **P1:** A complete historical-data privacy/provenance audit cannot be made from this shallow clone. Obtain a full-history review and owner confirmation without rewriting history or exposing data.
- **P2:** Release provenance is improved in local verifier output, but no versioned package, release manifest, or release exists. The verifier still needs a committed clean-run report tied to the exact final artifact.
- **P2:** The current secret-marker scanner remains heuristic; Gitleaks is configured, but its latest baseline run was not sufficient to establish all security gates. The workbook scan does not inspect compiled VBA behavior or replace specialist review.

Current GitHub evidence for the baseline commit: Gitleaks passed; CodeQL, Scorecard, and workbook-consistency runs required maintainer action. These runs must not be recorded as passed. Production approval remains **BLOCKED**.

### Synchronizer follow-up

The synchronizer now rejects a VBA module sector chain that ends in a free-sector or FAT-sector marker rather than the required end-of-chain marker. Synthetic corruption tests also cover cycles and out-of-range links, and verify that a disposable workbook remains byte-for-byte unchanged on rejection. This closes only these focused cases; it does not establish comprehensive compound-file validation or Excel compilation.

### Linux validation follow-up

Linux validation is implemented as a separate hosted and local gate. It runs Python tests, package/source/security checks, and a headless LibreOffice Calc disposable-copy round trip. It preserves and hashes the original campaign workbook and production control workbook, and it never opens or saves the production `.xlsm` through LibreOffice or general-purpose spreadsheet libraries. The Linux gate does not execute VBA, prove Excel behavior, or approve release. Desktop compilation, runtime, physical-button, runner-isolation, and governance evidence remain blocked.
