# Repository Verification

- Commit: `1f0bbee9cc38dd13967f841699bbd4a3bdaa19ef`
- Working tree dirty: `False`
- Scope: Linux validation only; not a release approval
- Status: **PASS**
- Platform: `Linux-6.12.115-adc.6-x86_64-with-glibc2.39`
- Python: `3.12.3`

- **artifact_provenance: PASS** — Tracked workbook/source and normalized embedded source hashes recorded.
  - `Foodbank_Donation_Counter.xlsm` SHA-256: `b8558de543e4549a68fac99d125354957e36723bf3d511ddb5871955af18e413`
  - `Foodbank_Donation_Counter.bas` SHA-256: `23a4ee875fde4bfce1e87efdbd89ce25dfe7afe211d6aa7b5f5a0e5b3eaa2dca`
  - `En - Holiday Foodbank Campaign.xlsx` SHA-256: `125fcef8b1d92537f16223d815f9fc259b916940e61c430756e6ab358309b409`
  - `authoritative_vba_normalized_sha256` SHA-256: `23a4ee875fde4bfce1e87efdbd89ce25dfe7afe211d6aa7b5f5a0e5b3eaa2dca`
  - `embedded_vba_source_normalized_sha256` SHA-256: `23a4ee875fde4bfce1e87efdbd89ce25dfe7afe211d6aa7b5f5a0e5b3eaa2dca`
  - `vba_project_sha256` SHA-256: `457bd3da1f15f0f38814a3217ef61baad4fcfcba754a1ec4c21a9c3aa1a61d19`
- **python_tests: PASS**
- **workbook_package: PASS** — Both workbook ZIP packages are valid.
- **vba_source: PASS** — Standalone and embedded VBA source match.
- **security_markers: PASS** — No configured private-key or AWS access-key markers found.
- **workbook_security: PASS**
- **libreoffice_compatibility: PASS** — Calc recalculated a synthetic formula and preserved cell values in a disposable synthetic campaign copy; VBA and Excel compatibility were not tested.
- **vba_compilation: NOT_EXECUTED** — Not included in Linux validation.
- **runtime_integration: NOT_EXECUTED** — Not included in Linux validation.
- **physical_button: NOT_EXECUTED** — Not included in Linux validation.
- **Release ready: No** — Excel-only gates remain unverified.
