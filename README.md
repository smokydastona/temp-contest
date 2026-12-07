# Foodbank Donation Counter

The donation counter is intended to refresh a cashier summary in the campaign workbook from a separate macro-enabled control workbook.

**Hard requirement:** The summary must display each cashier ID, the total number of donations for that cashier, and the total donation dollar value for that cashier.

## Release status

**NOT APPROVED FOR PRODUCTION RELEASE — DESKTOP EXCEL VERIFICATION OUTSTANDING.** Local package checks do not prove that VBA compiles or that the button, update, rollback, and preservation behavior work in licensed desktop Excel. Release requires a successful manually dispatched run and review of its uploaded report.

The source implements cashier dollar totals and transaction grouping, but these changes have not been verified in desktop Excel. See [`docs/RELEASE_CHECKLIST.md`](docs/RELEASE_CHECKLIST.md) before use.
The repository audit, requirements traceability, test evidence, and production gaps are recorded in [`docs/audit/`](docs/audit/).

## Workbooks and usage

- `En - Holiday Foodbank Campaign.xlsx` is a **synthetic test fixture**, not real transaction or employee data. It contains 5,000 mock transactions and 250 mock cashiers. Keep it as `.xlsx`.
- `Foodbank_Donation_Counter.xlsm` is the separate control workbook. Its single prominent button is **UPDATE DONATION COUNTS**.
- `Foodbank_Donation_Counter.bas` is the authoritative VBA source.

Open both workbooks in the same desktop Excel session. The macro excludes the control workbook, validates the campaign filename, worksheet, and required headers, rejects duplicate or unsafe candidates, then asks you to confirm the full path before changing the summary. It never saves the campaign workbook. Review the results and save it yourself. See [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md).

Repository documentation records earlier campaign workbook versions as synthetic. The historical 162-row snapshots do not contain explicit mock-data labels, so this repository cannot independently prove their provenance; owner confirmation and privacy review remain outstanding. For actual use, supply your own authorized source workbook locally, with the expected name or a numbered copy such as `En - Holiday Foodbank Campaign(1).xlsx`. Do not commit real employee or transaction data to this public repository.

## Required counting and data handling

The required summary must show **cashier ID, donation count, and donation dollar total** for each cashier. Repeated nonblank transaction IDs count as one donation with their dollar values combined; blank IDs count per valid donation line. Conflicting cashiers are an error, and an invalid amount excludes the entire transaction for review.

If a nonblank transaction ID has identical qualifying source rows, its entire donation group is excluded and listed for review. Distinct source lines still combine. Exact duplicates match values and types across every source column, excluding row position, formulas, and formatting. Remove or correct the duplicates in the source and rerun; the macro does not remove them automatically.

The macro matches the normalized `Item Description` `Holiday Food Bank Donation`, optionally followed by a dollar value such as `$2`, `$5`, `$10`, or `$0.25`, ignoring case. Positive amounts in whole cents, including round-ups, are included; `Items Quantity` is not used. Cashier IDs are trimmed and internal whitespace normalized, while case distinctions and leading-zero text IDs remain distinct. Invalid and ambiguous records are listed for review. Source transaction cells are not modified.

The summary sheet uses an ownership marker, version, and output fingerprint. Existing content is only replaceable when the sheet is empty, marked and structurally valid, or matches the narrowly recognized legacy layout after explicit confirmation. Unexpected content, formulas, merges, tables, comments, shapes, or recovery-sheet collisions stop the update. A previous summary is retained as a recovery sheet during publication and restored if a later stage fails.

## Development and verification

Install test dependencies and run workbook package, source-synchronization, static-safety, and independent reference-model checks:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

For a machine-readable consolidated verifier, run:

```text
python tools/verify_repository.py --all --json reports/verification.json --markdown reports/verification.md
```

The `--all` mode returns a nonzero status on Linux and whenever desktop Excel verification is not executed. Use `--unit --workbook --vba --security` for a local check that does not claim desktop execution. The `--python-oracle` and legacy `--oracle` options run the Python suite, not a desktop Excel comparison.

After every `.bas` change, run `python scripts/sync_embedded_vba.py` and include the updated `.xlsm` in the same change. The embedded module must match the complete `.bas` text exactly, except for Windows versus Unix line endings. The **Verify embedded VBA** check runs on pushes and pull requests; configure it as a required branch-protection check to block mismatched merges. The synchronizer resizes the module stream within the existing compound-file FAT capacity; it does not compile or regenerate VBA P-code, so desktop Excel verification remains required.

To recreate the public fixture from scratch, run `python scripts/generate_mock_campaign.py --force`. This overwrites the workbook with synthetic data; never use it on a real campaign workbook.

The manually dispatched **Excel Integration Tests** workflow requires a dedicated Windows runner labeled `self-hosted`, `windows`, and `excel`, licensed and activated desktop Excel, and a logged-in interactive session. See [`tests/README.md`](tests/README.md), [`docs/TESTING.md`](docs/TESTING.md), and [`docs/RELEASE_CHECKLIST.md`](docs/RELEASE_CHECKLIST.md).

Repository security checks are defined for CodeQL, Gitleaks, dependency review, and OpenSSF Scorecard. Their successful execution and the repository's branch-protection and runner settings must be verified by an authorized maintainer; configuration alone is not evidence that these gates are enforced.
