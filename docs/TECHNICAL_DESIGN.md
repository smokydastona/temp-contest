# Technical design

## Workbook responsibilities

- `En - Holiday Foodbank Campaign.xlsx` remains the data workbook. `Prioritization` is the source sheet; `Cashier Donation Summary` is the intended output sheet.
- `Foodbank_Donation_Counter.xlsm` is the control surface. Its one form button is assigned to `UpdateCashierDonationCounts`.
- `Foodbank_Donation_Counter.bas` is the authoritative readable module source. The embedded module source is checked against it by `tests/test_workbook_structure.py`.

The macro searches all open workbooks by the expected filename, rejects missing/duplicate/read-only/wrong-format matches, then requires the `Prioritization` sheet and unique row-1 headers: `Cashier`, `Item Description`, and `Subtotal of Transactions $`. Header matching trims/collapses whitespace and ignores case. It does not depend on column letters.

## Qualification and totals

A trimmed, normalized, case-insensitive description prefix match against `Holiday Food Bank Donation` qualifies a donation line. Each matching line contributes one donation; quantity is not read. A qualifying line contributes its recorded subtotal only when that amount is numeric, positive, and exact to two decimal places. Text amounts accept an invariant decimal point with at most two fractional digits. Zero, negative, missing, malformed, unsupported, out-of-range, and sub-cent amounts are rejected and reviewed. Blank cashier identifiers are reviewed. Blank descriptions with other transaction values are reviewed because qualification cannot be established.

Amounts and aggregated totals use VBA `Currency`; validation rejects fractions of a cent before aggregation. Cashier dictionaries are built from the full discovered source range, and sorted cashier totals are reconciled against the grand count and amount before output begins.

`LastUsedRow` and `LastUsedColumn` use `Find` with `LookIn:=xlValues` and explicit search settings, so formatting alone does not extend the input. Each source column is loaded into memory and normalized to a two-dimensional array to handle scalar one-cell ranges. Output and review data are written in arrays. No fixed cashier, date, or source-row limit is used beyond Excel's worksheet capacity.

## Output layout

The source workbook's `Cashier Donation Summary` sheet is refreshed in place:

- `A1:C1`: cashier summary headers.
- `A2:C...`: sorted cashier rows and the grand total.
- `E1:F5`: donation count, donation dollars, cashier count, and records requiring review.
- Below the totals: review entries with source worksheet, source row, cashier, description, original amount, specific reason, and status.

The counter workbook's `Dashboard!C12` is the user-facing update status. `Dashboard!C14` is reserved for the integration harness's PASS/FAIL marker; it is not the production update status. This resolves the prior conflicting cell references.

The macro does not write to the source transaction area, save the source workbook, or close the user's campaign workbook. Before refreshing an existing summary, it makes a temporary worksheet copy and removes that copy after a successful refresh; on an output error it restores the prior summary. Excel application screen updating, events, calculation mode, and temporary `DisplayAlerts` changes are restored and restoration failures are reported. The summary remains unsaved until the user saves the campaign workbook.

## Embedded VBA boundary

`scripts/sync_embedded_vba.py` replaces the compressed VBA module source stream inside the existing `.xlsm` package and verifies that the extracted source matches the `.bas`. It preserves the workbook's other ZIP parts, existing control, and macro assignment. It does **not** regenerate or validate compiled VBA P-code, so an Excel open/compile and button-driven integration run remain release gates.
