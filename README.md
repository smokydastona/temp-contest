# Foodbank Donation Counter

The donation counter refreshes a **donation-count-only** cashier summary in the campaign workbook from a separate macro-enabled control workbook.

## Release status

**NOT APPROVED FOR PRODUCTION RELEASE — DESKTOP EXCEL VERIFICATION OUTSTANDING.** Local package checks do not prove that VBA compiles or that the button, update, rollback, and preservation behavior work in licensed desktop Excel. Release requires a successful manually dispatched run and review of its uploaded report.

## Workbooks and usage

- `En - Holiday Foodbank Campaign.xlsx` is the source transaction workbook. Keep it as `.xlsx`.
- `Foodbank_Donation_Counter.xlsm` is the separate control workbook. Its single prominent button is **UPDATE DONATION COUNTS**.
- `Foodbank_Donation_Counter.bas` is the authoritative VBA source.

Open both workbooks in the same desktop Excel session. The macro excludes the control workbook, validates the campaign filename, worksheet, and required headers, rejects duplicate or unsafe candidates, then asks you to confirm the full path before changing the summary. It never saves the campaign workbook. Review the results and save it yourself. See [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md).

## Counting and data handling

Only a trimmed, case-insensitive exact `Item Description` value of `Holiday Food Bank Donation` qualifies. One source line counts as one donation; `Items Quantity` is not used. Cashier IDs are trimmed and internal whitespace is normalized, while case distinctions and leading-zero text IDs remain distinct.

The published summary contains cashier donation counts, nonfinancial reconciliation counts, and review-required records; it has no monetary totals or financial KPIs. Amounts are validated internally and never reported. Invalid donation lines and ambiguous or malformed records are visible in the review section with source row, reason, and corrective action. Source transaction cells are not modified.

The summary sheet uses an ownership marker, version, and output fingerprint. Existing content is only replaceable when the sheet is empty, marked and structurally valid, or matches the narrowly recognized legacy layout after explicit confirmation. Unexpected content, formulas, merges, tables, comments, shapes, or recovery-sheet collisions stop the update. A previous summary is retained as a recovery sheet during publication and restored if a later stage fails.

## Development and verification

Install test dependencies and run package/source checks:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

`scripts/sync_embedded_vba.py` embeds the `.bas` source in the existing workbook and verifies the extracted source. It can extend the module stream within the workbook's existing compound-file FAT capacity. It does not compile or regenerate VBA P-code.

The manually dispatched **Excel Integration Tests** workflow requires a dedicated Windows runner labeled `self-hosted`, `windows`, and `excel`, licensed and activated desktop Excel, and a logged-in interactive session. See [`tests/README.md`](tests/README.md), [`docs/TESTING.md`](docs/TESTING.md), and [`docs/RELEASE_CHECKLIST.md`](docs/RELEASE_CHECKLIST.md).
