# User guide

## Before starting

**Hard requirement:** The summary must display each cashier ID, the total number of donations for that cashier, and the total donation dollar value for that cashier.

**Do not use this version in production:** the revised business rules and dashboard button have not been verified in desktop Excel.

The workbook distributed in this repository contains **mock data for testing only**: 5,000 synthetic transactions and 250 synthetic cashier IDs. It is not a real campaign report. For actual use, obtain the source workbook through an authorized channel and keep employee and transaction data out of this public repository.

Use desktop Microsoft Excel on Windows. The source must be a writable, saved `.xlsx` named `En - Holiday Foodbank Campaign.xlsx` or a numbered copy such as `En - Holiday Foodbank Campaign(1).xlsx` or `En - Holiday Foodbank Campaign (12).xlsx`. Keep the counter as a separate `.xlsm`, and open both in the same Excel session.

Follow your organization's macro-security policy. Do not disable macro security globally. Excel Online and mobile Excel are not supported or verified.

## Run the update

1. Open the campaign workbook and `Foodbank_Donation_Counter.xlsm`.
2. Enable the counter macro only if your organization's policy permits.
3. Click **UPDATE DONATION COUNTS**.
4. Verify the confirmation shows the intended workbook's full path and unsaved-change state. Select **Yes** only if it is the workbook you intend to update; **No** cancels without changing the campaign workbook.
5. Review `Cashier Donation Summary`, including reconciliation counts and the review section.
6. Save the campaign workbook manually after review. The macro never saves it.

The counter excludes itself, enumerates open workbooks, and validates the expected filename or numbered copy, `.xlsx` format, saved full path, `Prioritization` worksheet, and unique required headers. If more than one matching campaign workbook is open, including an original and a numbered copy, it refuses to choose between them. A closed source, read-only source, unsaved source, malformed workbook, or ambiguous match is an error; correct the condition and retry.

## Interpret and correct results

The required summary must show each cashier ID, donation count, and donation dollar total. A repeated nonblank transaction ID represents one donation with combined dollar values; blank IDs count per valid line. Conflicting cashiers are an error; if any donation amount in a transaction is invalid, the entire transaction must be excluded and reviewed.

Identical qualifying source rows with a nonblank transaction ID exclude the entire donation group, including its other donation lines, for review. Exact duplicates have matching values and types across all source columns; row positions, formulas, and formatting are not compared. Different lines with the same ID still combine, even when their amounts match. Blank IDs remain counted per valid line. Remove or correct duplicates yourself and rerun; no source rows are automatically changed.

A normalized description of `Holiday Food Bank Donation`, optionally followed by a dollar value such as `$2`, `$5`, `$10`, or `$0.25`, identifies a donation. Matching ignores case. Quantity does not multiply the count. Cashier IDs are normalized for surrounding and repeated whitespace but remain case-sensitive and distinct when their stored identifiers differ.

Any positive transaction amount in whole cents, including a round-up, can count. Invalid donation lines and affected transaction groups are excluded and listed with a reason and suggested correction. Other campaign-like descriptions, blank descriptions, and malformed descriptions are also listed for review when detected. The review section identifies the source worksheet and row, transaction ID when the source provides one, cashier ID, description, reason, and corrective action.

Correct the original transaction row, then click the button again. The summary is rebuilt from current source data, so corrected or removed review entries do not accumulate. The source transaction values, formulas, formatting, other worksheets, and save state are not changed by the macro; the summary is an intentional output.

## Collision, recovery, and errors

The summary is refreshed only if it is empty, has a valid application ownership marker, or matches the exact legacy cashier-summary layout. Unexpected values or formulas anywhere on the sheet, merged cells, tables, comments, shapes, charts, protection, an unsupported ownership marker, or an existing `_DCCRecovery` sheet causes the macro to stop. Do not delete unexpected content to make the macro run. Save a separate copy of the workbook, preserve the affected sheet, and ask the workbook owner to identify the content before retrying.

During an update, the previous summary is temporarily renamed `_DCCRecovery`. If publication fails, the macro attempts to restore it. If automatic recovery fails, the status and error message identify the retained recovery sheet; do not delete either summary or recovery sheet and do not save until the workbook owner has reviewed both. The recovery sheet can be renamed `Cashier Donation Summary` only after confirming the published sheet is the failed/incomplete output and preserving a separate copy.

Read the status and error text in the counter workbook. No successful completion message means you must review the campaign workbook and recovery status before saving. Excel settings are restored to the values captured before the run; if Excel reports a restoration warning, correct that setting before continuing.
