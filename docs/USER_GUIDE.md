# User guide

## Before starting

Use desktop Microsoft Excel on Windows. The campaign workbook must be writable and named exactly `En - Holiday Foodbank Campaign.xlsx`. Keep it as `.xlsx`; the counter remains a separate `.xlsm`.

Follow your organization's macro-security policy. Do not disable macro security globally. If needed, use an organization-approved signed macro or trusted location. Excel Online and mobile Excel are not supported or verified.

## Update counts

1. Open `En - Holiday Foodbank Campaign.xlsx` in Excel.
2. Open `Foodbank_Donation_Counter.xlsm` in the same Excel session and enable its macro only if permitted by your organization's policy.
3. Click **UPDATE DONATION COUNTS**.
4. Review the `Cashier Donation Summary` sheet in the campaign workbook, including the review section.
5. Save the campaign workbook yourself when satisfied. The macro never saves it automatically.

The counter locates the source by its exact workbook filename; no worksheet selection, data copying, module import, or Developer-menu operation is required. If the source is closed, read-only, or duplicated in the session, follow the error message and correct that condition before retrying.

## Read the refreshed summary

`Cashier Donation Summary` contains a cashier-level donation count and dollar total, a grand total, a small campaign-at-a-glance block, and a list of records requiring review. Correct source data only in the original transaction sheet. Click the button again to rebuild the summary from the full current source; corrected records disappear from review on the next refresh.

Every qualifying transaction line counts once even when `Items Quantity` is greater than one. Donation amounts must be greater than zero and exact to cents. Zero, negative, missing, malformed, unsupported, and sub-cent amounts are excluded and flagged; blank cashier identifiers are also flagged. Review entries identify the original worksheet and row and do not alter source transactions.

## If something goes wrong

Read the error shown on the counter's status area. Common causes are a closed or duplicate source workbook, a read-only campaign file, protected workbook structure, or missing/ambiguous source headings. No successful message means the refresh did not complete. The source workbook is not automatically saved.
