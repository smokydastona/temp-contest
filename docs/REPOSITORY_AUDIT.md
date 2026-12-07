# Repository Audit

This report summarizes the implementation audit. Detailed evidence is maintained in `docs/audit/` and machine-readable baseline evidence is in `reports/baseline_audit.json`.

## Verified baseline

- The standalone `Foodbank_Donation_Counter.bas` is the authoritative VBA source.
- The `.xlsm` workbook contains a synchronized embedded module and one dashboard button assigned to `UpdateCashierDonationCounts`.
- The Python reference model independently covers cashier counts, dollar totals, transaction grouping, exact duplicate groups, blank IDs, invalid groups, and reconciliation.
- The campaign workbook is a synthetic fixture and must not be saved by production VBA or test operations.

## Confirmed implementation risks

- Desktop Excel compilation and P-code validation remain infrastructure-dependent.
- Source synchronization is strong for source text and ZIP package preservation but does not regenerate P-code.
- Physical button acceptance requires manual desktop testing.
- Repository settings and runner isolation cannot be claimed without owner-visible settings or workflow evidence.

## Improvements implemented in this audit

- Added a unified repository verifier with machine-readable and Markdown reports.
- Added independent VBA source, VBA project, ZIP package, and package-preservation utilities.
- Strengthened the synchronizer to reject any unrelated uncompressed ZIP-member change.
- Added deterministic package-integrity and synchronizer-failure tests.
- Added Python reference benchmarks for 162 through 100,000 synthetic rows.
