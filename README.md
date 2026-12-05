# Foodbank Donation Counter

The donation counter refreshes a **donation-count-only** cashier summary in the campaign workbook from a separate macro-enabled control workbook.

## Release status

**NOT APPROVED FOR PRODUCTION RELEASE — DESKTOP EXCEL VERIFICATION OUTSTANDING.** Local package checks do not prove that VBA compiles or that the button, update, rollback, and preservation behavior work in licensed desktop Excel. Release requires a successful manually dispatched run and review of its uploaded report.

The owner has additionally requested transaction-ID grouping and cashier dollar totals. **These requirements are not implemented:** the current macro still counts qualifying lines separately and publishes counts only. See [`docs/RELEASE_CHECKLIST.md`](docs/RELEASE_CHECKLIST.md) before use.

## Workbooks and usage

- `En - Holiday Foodbank Campaign.xlsx` is a **synthetic test fixture**, not real transaction or employee data. It contains 5,000 mock transactions and 250 mock cashiers. Keep it as `.xlsx`.
- `Foodbank_Donation_Counter.xlsm` is the separate control workbook. Its single prominent button is **UPDATE DONATION COUNTS**.
- `Foodbank_Donation_Counter.bas` is the authoritative VBA source.

Open both workbooks in the same desktop Excel session. The macro excludes the control workbook, validates the campaign filename, worksheet, and required headers, rejects duplicate or unsafe candidates, then asks you to confirm the full path before changing the summary. It never saves the campaign workbook. Review the results and save it yourself. See [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md).

Earlier versions of the campaign workbook in Git history also contained synthetic data, not actual cashier data. For actual use, supply your own authorized source workbook locally, with the expected name or a numbered copy such as `En - Holiday Foodbank Campaign(1).xlsx`. Do not commit real employee or transaction data to this public repository.

## Counting and data handling

The normalized `Item Description` must be `Holiday Food Bank Donation`, optionally followed by a dollar value such as `$2`, `$5`, `$10`, or `$0.25`. Matching ignores case. Any positive transaction amount in whole cents, including round-ups, can count; zero, negative, and invalid amounts require review. One qualifying source line counts as one donation; `Items Quantity` is not used. Cashier IDs are trimmed and internal whitespace is normalized, while case distinctions and leading-zero text IDs remain distinct.

The published summary contains cashier donation counts, nonfinancial reconciliation counts, and review-required records; it has no monetary totals or financial KPIs. Amounts are validated internally and never reported. Invalid donation lines and ambiguous or malformed records are visible in the review section with source row, reason, and corrective action. Source transaction cells are not modified.

The summary sheet uses an ownership marker, version, and output fingerprint. Existing content is only replaceable when the sheet is empty, marked and structurally valid, or matches the narrowly recognized legacy layout after explicit confirmation. Unexpected content, formulas, merges, tables, comments, shapes, or recovery-sheet collisions stop the update. A previous summary is retained as a recovery sheet during publication and restored if a later stage fails.

## Development and verification

Install test dependencies and run package/source checks:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

After every `.bas` change, run `python scripts/sync_embedded_vba.py` and include the updated `.xlsm` in the same change. The embedded module must match the complete `.bas` text exactly, except for Windows versus Unix line endings. The **Verify embedded VBA** check runs on pushes and pull requests; configure it as a required branch-protection check to block mismatched merges. The synchronizer resizes the module stream within the existing compound-file FAT capacity; it does not compile or regenerate VBA P-code, so desktop Excel verification remains required.

To recreate the public fixture from scratch, run `python scripts/generate_mock_campaign.py --force`. This overwrites the workbook with synthetic data; never use it on a real campaign workbook.

The manually dispatched **Excel Integration Tests** workflow requires a dedicated Windows runner labeled `self-hosted`, `windows`, and `excel`, licensed and activated desktop Excel, and a logged-in interactive session. See [`tests/README.md`](tests/README.md), [`docs/TESTING.md`](docs/TESTING.md), and [`docs/RELEASE_CHECKLIST.md`](docs/RELEASE_CHECKLIST.md).
