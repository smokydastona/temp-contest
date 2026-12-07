# Repository audit

Audit date: 2026-12-05

## Fresh audit follow-up — 2026-12-07

This follow-up supersedes earlier branch, pull-request, test-count, and release-inventory observations below where they disagree. The audited baseline is commit `cca358f7b96961d35387f300712fa474fc0a2cec`; the worktree was clean before implementation changes.

- Remote branch inventory: only `main`. No open pull requests; PRs #1-#4, #6, and #7 are merged; disposable PR #5 is closed without merge. No Git tags or GitHub releases were found.
- The checkout is shallow, so the complete repository history and all historical workbook blobs could not be independently audited from this clone. Do not treat this as a completed historical privacy/provenance review.
- On the baseline commit, 50 Python tests passed under an isolated Python 3.12 environment installed from `tests/requirements-excel.txt`. Running from the system Python without those dependencies failed; that is an environment mismatch, not a passing check.
- Baseline SHA-256: control workbook `b8558de543e4549a68fac99d125354957e36723bf3d511ddb5871955af18e413`; authoritative VBA `23a4ee875fde4bfce1e87efdbd89ce25dfe7afe211d6aa7b5f5a0e5b3eaa2dca`; campaign fixture `125fcef8b1d92537f16223d815f9fc259b916940e61c430756e6ab358309b409`; embedded VBA project `457bd3da1f15f0f38814a3217ef61baad4fcfcba754a1ec4c21a9c3aa1a61d19`.
- The baseline workbooks contain 13 and 10 ZIP members respectively. Targeted package inspection found no external relationships or obvious embedded/ActiveX/macro-sheet parts. This does not establish workbook provenance, absence of malicious content, P-code validity, or Excel behavior.
- GitHub reported one `Main` ruleset with enforcement disabled and `main` as unprotected. On the baseline commit, Gitleaks passed; CodeQL, Scorecard, and workbook-consistency push runs were `action_required`. Those results are not clean CI evidence.
- Production VBA compilation/runtime, physical dashboard-button acceptance, desktop differential execution, trusted runner-group isolation, full-history privacy review, and release packaging remain unverified or blocked.

The new OOXML scanner and expanded tests described in the implementation follow-up were added after this baseline and are not baseline results.

Audited branch: `main` at `85aeb30c1de83aee1ad0fdadf9623a6fe0431119`

## Scope and method

The audit inspected the tracked `main` tree, the repository's reachable commit history, available remote branches, pull requests, releases and tags, workbook packages, embedded VBA/source synchronization, Python and VBA tests, fixture/synchronization scripts, Actions workflows, and user/technical/release documentation. Historical workbook scans were performed locally; cell contents were not copied into this report.

The working tree was clean at the start of the audit. No commits, tags, releases, pull requests, history rewrites, or repository-setting changes were made.

## Repository inventory

Tracked files on `main` at the audited commit:

```text
.github/workflows/excel-integration.yml
.github/workflows/workbook-consistency.yml
.gitignore
CHANGELOG.md
En - Holiday Foodbank Campaign.xlsx
Foodbank_Donation_Counter.bas
Foodbank_Donation_Counter.xlsm
README.md
Thrifty_Foods_Holiday_Cashier_Contest_colorized.png
docs/RELEASE_CHECKLIST.md
docs/TECHNICAL_DESIGN.md
docs/TESTING.md
docs/USER_GUIDE.md
scripts/build_test_workbook.py
scripts/generate_mock_campaign.py
scripts/sync_embedded_vba.py
tests/README.md
tests/requirements-excel.txt
tests/test_workbook_structure.py
tests/vba/DonationCounterIntegration.bas
tests/vba/DonationCounterTestHooks.bas
```

`Foodbank_Donation_Counter.bas` is the documented authoritative module. The `.xlsm` package contains a synchronized copy and one dashboard button assigned to `UpdateCashierDonationCounts`. The `.xlsx` fixture contains 5,000 rows labelled as mock data and 250 mock cashier IDs. The package checks pass locally; this does not establish that the VBA project compiles or runs correctly in Excel.

The project has 17 reachable commits on `main`. Remote branch `implementation/audit-remediation` is two commits ahead and zero behind, with no pull request. Its changes include a new fail-closed rule for identical source rows sharing a transaction ID and replacing the PNG poster with a PDF. The duplicate-row rule changes the documented rule that repeated transaction IDs count once and their dollar amounts are combined; it is not on `main` and should not be merged without explicit owner approval of that business-rule change.

No pull requests, releases, or tags were returned by the repository APIs. No release package or checksum record is published.

## Findings

| ID | Severity | Finding and evidence | Affected files/settings | Recommended correction | Verification |
|---|---|---|---|---|---|
| AUD-001 | P0 release gate | Desktop Excel compilation, runtime behavior, recovery, and a physical dashboard-button test remain unverified. The integration workflow instruments a disposable control-workbook copy and invokes `Application.Run`; it does not physically click the production workbook button. | `Foodbank_Donation_Counter.xlsm`, `Foodbank_Donation_Counter.bas`, `.github/workflows/excel-integration.yml`, `tests/vba/DonationCounterIntegration.bas`, `docs/TESTING.md` | Run the trusted Windows/Excel workflow and the documented manual acceptance test against the production workbook; retain reviewed evidence. | Successful Excel compile/runtime report plus recorded physical-click acceptance evidence. |
| AUD-002 | P1 | The existing VBA harness has a VBA-side expected-value calculation and focused transaction-group cases, but no independent Python oracle existed at the audit baseline. The broad helper counts rows and sums row amounts without independently modeling transaction groups. | `tests/vba/DonationCounterIntegration.bas`, `tests/test_workbook_structure.py` | Maintain an independent model of the documented rules and test group-level edge cases; compare its expectations with desktop results where possible. | Pure-Python rule tests plus desktop Excel report demonstrating matching count and dollar totals. |
| AUD-003 | P1 operational blocker | Workflow run `47478564380` concluded `action_required`, has zero jobs/check runs, and has no job logs. Its public run page states that the workflow is awaiting maintainer approval. Other recent runs on both `main` and `implementation/audit-remediation` show the same state. | GitHub Actions approval settings and workflow runs | A maintainer must approve the pending run in GitHub Actions before any jobs execute, then review the resulting logs and artifacts. The available API does not expose the repository Actions-approval settings. | Run progresses beyond approval, jobs execute, and results are reviewed. |
| AUD-004 | P1 | The Excel job uses a self-hosted Windows runner. Its YAML guard checks `main`, but workflow files can be changed on another ref; the guard alone is not a security boundary. Runner-group restrictions and isolation were not verifiable from this session. | `.github/workflows/excel-integration.yml`, repository/organization runner settings | Restrict the runner group to this repository and trusted protected-branch/manual runs; isolate its Windows account and keep untrusted pull requests off the runner. | Owner verifies runner-group access and records the applicable GitHub settings and runner isolation evidence. |
| AUD-005 | P2 potential privacy/provenance risk | Current fixture rows are explicitly mock-labelled. Historical campaign workbooks include 162-row snapshots without explicit mock labels. Local scans found 11 distinct cashier-field values in those snapshots and no email-, phone-, or name-like matches in that field. Repository documentation says the records were synthetic, but the repository cannot independently prove their provenance or rule out sensitive data in other fields. This is not a confirmed privacy incident. | Historical `.xlsx` blobs, `README.md`, `docs/RELEASE_CHECKLIST.md` | Obtain owner confirmation of historical provenance and inspect the complete workbook contents before representing those snapshots as synthetic or preparing external release material. Do not rewrite or delete history without explicit authorization. | Owner records provenance confirmation; a documented privacy review covers every historical workbook field and embedded part. |
| AUD-006 | P2 governance gap | Branch protection/rulesets and Actions permission settings could not be independently inspected: the GitHub App received HTTP 403 for those settings endpoints. The repository API did report admin access, but that is not evidence that protections are configured. | GitHub repository settings | Owner configures and verifies required reviews/checks, protected `main`, force-push restrictions, and restricted runner access. | Record a settings screenshot or API result from an authorized owner context; confirm required checks appear and block a failing test. |
| AUD-007 | P2 release gap | No releases or tags exist; production workbook versioning, checksums, and a user-facing release package are absent. | Release process and documentation | Create a versioned release only after all release gates pass; include the production `.xlsm`, authoritative `.bas`, user instructions, changelog, SHA-256 checksums, and evidence. Keep test fixtures clearly identified as test-only. | Rebuild/checksum the package and verify the release assets and checklist against the reviewed commit. |
| AUD-008 | P2 branch divergence | The owner has approved rejecting exact duplicate qualifying rows within a nonblank transaction ID group; distinct lines still combine, blank IDs remain per-line. The ahead branch includes this rule but also changes poster format. | `implementation/audit-remediation` commits `5734cd5` and `787753a`; current behavior is implemented on `main` in the follow-up commit. | Keep the branch separate; review its poster-format change independently. No duplicate-rule merge is needed. | Current Python tests pass; desktop VBA tests for duplicate groups remain unrun. |
| AUD-009 | P2 security evidence gap | No CodeQL analysis was available (`no analysis found`). The secret-scanning alerts endpoint returned HTTP 403, so the session cannot establish whether alerts exist. Neither response proves that the repository is free of findings. | GitHub security settings/alerts | Run the configured static and secret scans after workflow approval; owner reviews any alerts and enables required security features where available. | Successful scan results and owner-reviewed alert state. |

## Files and workbook/package observations

- The campaign fixture has two visible worksheets and no detected external workbook links. Historical package checks found no hidden campaign sheets. Those checks do not prove source-data provenance.
- The production `.xlsm` embeds exactly one module containing the update macro; local extraction matches the authoritative `.bas` text except line-ending normalization.
- `scripts/sync_embedded_vba.py` rewrites the module stream and verifies extraction/package integrity. It does not regenerate VBA P-code or compile the project.
- Both workflows used immutable action references at the baseline. This implementation updates the core action pins and adds security workflows with least-privilege token permissions.
- No license file exists. No license terms were changed or invented.
- No `CODEOWNERS` file was added: the repository evidence identifies one owner, and assigning that same sole maintainer as a required code owner can make independent review impossible or block the maintainer's own pull requests. Add owners when a second authorized reviewer is designated.

## Audit limits

Follow-up decision, 2026-12-06: the owner approved rejecting exact duplicate qualifying source rows for review while retaining amount combination for distinct lines. The implementation now invalidates the whole affected transaction group. This supersedes the approval blocker in AUD-008 for duplicate-row semantics only; the ahead branch was not merged, and its other changes remain separate.

Follow-up decision, 2026-12-07: the owner approved replacing the PNG poster with the branch's PDF while retaining the newer VBA and workbook on `main`. The branch was integrated with those conflict resolutions; the duplicate-row runtime verification remains outstanding.

Historical workbook content and repository files were inspected locally. This audit cannot verify GitHub settings hidden by the session token, the provenance of historical records, licensed desktop Excel behavior, the physical button interaction, or any copy/artifact outside the Git repository.
