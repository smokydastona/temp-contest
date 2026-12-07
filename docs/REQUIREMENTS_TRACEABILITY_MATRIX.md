# Requirements traceability matrix

This is a historical snapshot. See `docs/audit/REQUIREMENTS_TRACEABILITY.md` for the current matrix.

This matrix maps the mandatory three-field cashier summary to implementation and verification evidence.

| Mandatory requirement | Implementation evidence | Automated evidence | Runtime acceptance evidence |
|---|---|---|---|
| Cashier ID | `Cashier Donation Summary` column 1; dynamic source cashier discovery | `test_published_summary_includes_required_cashier_totals` | Desktop Excel: verify every cashier from the source fixture |
| Number of donations | `Number of Donations` column 2; quantity-independent transaction counting | Integration harness expected-count assertions | Desktop Excel: quantity 2, duplicate ID, blank ID, and repeat-run cases |
| Total donation value ($) | `Total Donations ($)` column 3; exact cent-based currency aggregation | Integration harness expected-dollar assertions | Desktop Excel: reconcile cashier values and grand total |
| Grand count reconciliation | Cashier counts reconciled to the in-memory donation count | VBA reconciliation and integration assertions | Desktop Excel: success and failure report |
| Grand dollar reconciliation | Cashier dollar values reconciled to the in-memory dollar total | VBA exact-cent reconciliation and integration assertions | Desktop Excel: verify currency formatting and totals |
| Invalid or ambiguous record review | Review section with source row, transaction ID, cashier, reason, and corrective action | Integration harness invalid/blank/corrected-record cases | Desktop Excel: verify unresolved rows and corrected-row removal |
| Repeated transaction handling | Nonblank transaction IDs are grouped; blank IDs count per valid line | Integration grouping cases | Desktop Excel: duplicate, blank, conflicting-cashier cases |
| Dynamic growth | `LastUsedRow`/array-range discovery, dictionary aggregation | 10,000-row and synthetic load cases | Desktop Excel: appended rows and 25,000/50,000-row cases |

**Verification status:** implementation and local structural evidence are present. Runtime Excel evidence remains outstanding.
