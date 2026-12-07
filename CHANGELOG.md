# Changelog

## Unreleased

- Replaced the contest poster PNG with the approved PDF from the audit-remediation branch.
- Added Copilot repository instructions and a JSON-reporting CLI entry point for the existing isolated Windows Excel integration/oracle harness. Original workbook/source paths are preserved; desktop execution remains unverified.
- Added a synthetic desktop VBA-to-Python-oracle comparator using disposable instrumented workbooks; desktop execution remains unverified.
- With owner approval, identical qualifying source rows sharing a nonblank transaction ID now exclude the entire donation group for review. Distinct donation lines still combine; blank IDs still count per line.
- Fixed an overflow in the summary ownership fingerprint that could prevent an update from completing. Desktop Excel verification remains outstanding.
- Added an independent Python reference model and deterministic/generated regression tests for the documented transaction and currency rules.
- Added repository security/governance guidance, Dependabot, CodeQL, Gitleaks, dependency review, Scorecard, and issue/pull-request templates.
- Updated pinned workflow actions and ensured the Excel integration job records a `not_run` reason and uploads fallback reports when desktop execution does not produce artifacts.
- Removed failure-injection controls from production VBA; the Excel workflow instruments a disposable test copy. Added conservative checks and unrun regression cases for additional summary-sheet metadata.
- Implemented cashier donation counts and dollar totals with transaction-ID grouping and focused integration cases. Desktop Excel verification remains outstanding; production remains blocked.
- Documented the outstanding transaction-based dollar-total requirement and manual button acceptance; added a main-ref preflight for Excel integration.
- Expanded the synthetic campaign workbook to 5,000 transactions across 250 mock cashiers and added a reproducible fixture generator. Earlier workbook data was also synthetic.
- Require exact source-to-embedded VBA text equality apart from line endings, and check it on every push and pull request.
- Accept numbered campaign workbook copies and donation descriptions with dollar-value suffixes; retain review of invalid transaction amounts and ambiguous sources.
- Previously replaced monetary summary reporting with donation counts, nonfinancial reconciliation, and actionable review records.
- Added explicit workbook candidate validation/confirmation, application-owned summary checks, staged output publication, rollback, and Excel-state restoration.
- Removed the monetary report from the shipped campaign workbook template and updated the control dashboard and release documentation.
- Extended the VBA synchronizer to grow the embedded module stream within existing compound-file FAT capacity.
- Added package assertions for required summary headings. Desktop Excel compilation, functional integration, preservation, rollback, and large-load behavior remain unverified and block release.
