# Requirements

Stable requirement identifiers are recorded below. The detailed traceability matrix remains at `docs/audit/REQUIREMENTS_TRACEABILITY.md`.

| ID | Requirement | Verification | Status |
|---|---|---|---|
| PRES-01 | Preserve the Excel/VBA application and existing workbook behavior. | Workbook/package tests and desktop manual/automated gates. | Implemented; desktop evidence pending |
| PRES-02 | Summary shows cashier ID, donation count, and dollar total. | Python reference and workbook/VBA tests. | Implemented; desktop evidence pending |
| VBA-01 | Standalone `.bas` and embedded VBA source are identical except line endings. | `tools/vba_integrity/verify_source.py` and workbook tests. | PASS locally |
| VBA-02 | Synchronization preserves all unrelated workbook package members. | Synchronizer checks and package preservation tests. | PASS locally |
| VBA-03 | VBA P-code is compiled and validated in licensed desktop Excel. | Windows integration CLI and manual button test. | NOT_VERIFIED |
| REL-01 | Excel application settings are restored on every exit path. | VBA source/restoration harness. | Harness present; desktop pending |
| REL-02 | Publication preserves prior state and reports rollback truthfully. | VBA recovery harness and desktop integration. | NOT_VERIFIED |
| TST-01 | Independent Python oracle validates individual and grand totals. | Donation reference tests and desktop oracle. | PASS locally; desktop comparison pending |
| SEC-01 | Repository and workbook verification does not expose secrets or real campaign data. | Secret marker check and synthetic fixture tests. | PASS locally; Gitleaks remote run pending |
| PERF-01 | Reference-model benchmarks cover required workload sizes. | Unified verifier performance mode. | PASS locally for reference implementation |
| AUT-01 | Automated local validation produces honest JSON and Markdown reports. | `tools/verify_repository.py`. | PASS locally |
