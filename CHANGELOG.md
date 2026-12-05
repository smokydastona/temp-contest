# Changelog

## Unreleased

- Hardened workbook matching, source-header discovery, one-cell range normalization, amount validation, review reasons, reconciliation, and Excel application-state restoration.
- Added campaign summary KPIs and explicit review handling; donation count remains one per qualifying transaction line.
- Defined zero and negative donation amounts as invalid: exclude them from totals and flag them for review.
- Synchronized the `.xlsm` VBA source stream with the authoritative `.bas` module and added package-level checks.
- Expanded the Excel integration harness and clarified that actual desktop Excel execution remains unverified.
