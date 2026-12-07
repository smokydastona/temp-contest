# Production readiness audit

Audit date: 2026-12-04

This is a historical snapshot. See `docs/RELEASE_CHECKLIST.md` and `docs/audit/` for current evidence and outstanding gaps.

## Scope

This audit covers the tracked VBA, `.xlsm` and `.xlsx` packages, Python and VBA tests, GitHub Actions, documentation, fixture generation, synchronization tooling, and release process.

## Current critical findings

| ID | Severity | Finding | Correction | Status |
|---|---|---|---|---|
| REL-001 | P0 | Desktop Excel compilation and physical button execution are unverified | Run the licensed Excel integration workflow and retain its report | BLOCKED externally |
| REL-002 | P1 | Transaction-ID business rules require runtime evidence | Preserve grouping, blank-ID, conflicting-cashier, and invalid-row behavior; test in desktop Excel | IMPLEMENTED / NOT VERIFIED |
| REL-003 | P1 | Excel application-state restoration can be verified only in Excel | Integration harness tests success/failure/restoration paths | NOT VERIFIED |
| REL-004 | P1 | Historical workbook provenance cannot be established from repository contents alone | Owner must review repository history and external copies; keep synthetic fixtures only | REQUIRES HUMAN APPROVAL |
| REL-005 | P1 | Summary rollback and source preservation require desktop execution | Run failure-injected disposable-workbook cases and inspect before/after state | NOT VERIFIED |
| REL-006 | P2 | Production test hooks must remain outside production | Disposable copy instrumentation; static absence check | IMPLEMENTED / STATICALLY VERIFIED |
| REL-007 | P2 | Branch protection and runner restrictions require repository settings | Require protected `main`, required checks, restricted runner group and isolated account | REQUIRES HUMAN APPROVAL |
| REL-008 | P2 | Performance budgets require real measurements | Record desktop timings/memory at 5k, 10k, 25k, 50k and 100k rows | BLOCKED externally |

## Required three-field contract

The published summary must contain:

- `Cashier ID`
- `Number of Donations`
- `Total Donations ($)`

Documentation and local tests now use this contract. The campaign fixture is synthetic and no public fixture may contain real employee or transaction data.
