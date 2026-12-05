# Changelog

## Unreleased

- Removed failure-injection controls from production VBA; the Excel workflow instruments a disposable test copy. Added conservative checks and unrun regression cases for additional summary-sheet metadata.
- Implemented cashier donation counts and dollar totals with transaction-ID grouping and focused integration cases. Desktop Excel verification remains outstanding; production remains blocked.
- Added fail-closed review handling for exact duplicate qualifying source rows that share a transaction ID.
- Documented the outstanding transaction-based dollar-total requirement and manual button acceptance; added a main-ref preflight for Excel integration.
- Expanded the synthetic campaign workbook to 5,000 transactions across 250 mock cashiers and added a reproducible fixture generator. Earlier workbook data was also synthetic.
- Require exact source-to-embedded VBA text equality apart from line endings, and check it on every push and pull request.
- Accept numbered campaign workbook copies and donation descriptions with dollar-value suffixes; retain review of invalid transaction amounts and ambiguous sources.
- The summary contract requires cashier IDs, donation counts, and donation dollar totals.
- Added explicit workbook candidate validation/confirmation, application-owned summary checks, staged output publication, rollback, and Excel-state restoration.
- Removed obsolete single-column wording while preserving the required three-column summary and its reconciliation controls.
- Extended the VBA synchronizer to grow the embedded module stream within existing compound-file FAT capacity.
- Added package assertions for required summary headings. Desktop Excel compilation, functional integration, preservation, rollback, and large-load behavior remain unverified and block release.
