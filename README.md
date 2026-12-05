# Foodbank Donation Counter

The donation counter refreshes the cashier summary in the original campaign workbook using a separate, macro-enabled control workbook.

## Status

**Implemented; not yet production-verified in desktop Microsoft Excel.** The VBA source and embedded module source are synchronized, and the workbook-package checks pass. The Excel integration workflow has no recorded run, and this session cannot inspect the repository's self-hosted runner or run licensed desktop Excel. Do not treat the counter as release-ready until the release checks in [`docs/RELEASE_CHECKLIST.md`](docs/RELEASE_CHECKLIST.md) pass and the uploaded report has been reviewed.

## Workbooks and operating flow

- `En - Holiday Foodbank Campaign.xlsx` is the original transaction workbook. Keep it as `.xlsx`.
- `Foodbank_Donation_Counter.xlsm` is the separate control workbook with the **UPDATE DONATION COUNTS** button.
- `Foodbank_Donation_Counter.bas` is the readable VBA source for inspection and export.

Open the original campaign workbook and the counter workbook in the same desktop Excel session, enable the macro through your organization's approved policy, then click the button. The macro finds the campaign workbook by its expected filename, refreshes `Cashier Donation Summary`, and does not save the campaign workbook. Review the summary and save the original workbook yourself. See [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md).

## Counting rules

Each row whose trimmed, case-insensitive `Item Description` begins with `Holiday Food Bank Donation` is one donation line, regardless of `Items Quantity`. Its `Subtotal of Transactions $` is counted once. Cashier totals are aggregated dynamically; the grand total reconciles to the cashier rows.

Donation amounts must be numeric, positive, and exact to cents. Zero, negative, missing, malformed, unsupported, or sub-cent amounts are excluded from totals and shown in the review section with an explanation. A missing cashier also requires review. No return policy is inferred from report metadata.

## Development and verification

Run package/source checks with:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

The package synchronizer is available as `python scripts/sync_embedded_vba.py`. It updates the embedded VBA **source stream** while preserving the existing workbook package and button. It does not compile or regenerate VBA P-code. Static checks are not a substitute for opening the workbook in desktop Excel and running the integration workflow.

The manually dispatched **Excel Integration Tests** workflow requires a dedicated, licensed Windows Excel runner labeled `self-hosted`, `windows`, and `excel`. See [`tests/README.md`](tests/README.md) and [`docs/TESTING.md`](docs/TESTING.md).
