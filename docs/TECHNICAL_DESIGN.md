# Technical design

## Required output and current implementation

**Hard requirement:** The summary must display each cashier ID, the total number of donations for that cashier, and the total donation dollar value for that cashier. Repeated nonblank transaction IDs count as one donation with their dollar values combined; blank IDs count per valid donation line. Conflicting cashiers are an error, and an invalid donation amount excludes the entire transaction for review.

The source implements these rules, but runtime behavior remains unverified in desktop Excel.

## Repository and source of truth

- `Foodbank_Donation_Counter.bas` is the sole authoritative VBA module.
- `Foodbank_Donation_Counter.xlsm` contains the assigned dashboard button and synchronized VBA source. `scripts/sync_embedded_vba.py` replaces the source stream, verifies extraction, and preserves the workbook package.
- `En - Holiday Foodbank Campaign.xlsx` is a synthetic testing fixture with 5,000 mock transactions and 250 mock cashiers in `Prioritization`, plus an initially blank `Cashier Donation Summary` output sheet. `scripts/generate_mock_campaign.py` creates it from scratch without using real records.
- `tests/test_workbook_structure.py` validates package structure, button assignment, required output headings, and source synchronization including all whitespace except line-ending conventions. The push/PR workflow runs these checks; repository branch protection must require **Verify embedded VBA** to block merges on mismatch. `tests/vba/DonationCounterIntegration.bas` exercises the macro in desktop Excel.

## Source selection and confirmation

The update enumerates `Application.Workbooks`, excludes `ThisWorkbook`, and requires exactly one workbook named `En - Holiday Foodbank Campaign.xlsx` or the same base followed by a parenthesized sequence of digits, with optional spaces before the parentheses. It rejects multiple matching workbooks regardless of directory or suffix, unsaved workbooks without a path, read-only workbooks, and non-`.xlsx` formats. The candidate must contain `Prioritization` and unique row-1 headers `Cashier`, `Item Description`, and `Subtotal of Transactions $`; the optional `Transaction ID` header must not be duplicated. Header matching trims and collapses whitespace and ignores case. The full path, unsaved-change state, count preview, and review count are shown before an explicit Yes/No confirmation whose default is No.

## Qualification, validation, and reconciliation

`Prioritization` is read in one `Value2` array. The searched range extends to the last cell containing a value, so blank rows inside the range do not prevent later appended rows from being found. A donation requires `Holiday Food Bank Donation`, optionally followed by `$` and a decimal value with at most two fractional digits, matched case-insensitively after trimming and collapsing spaces/tabs/nonbreaking spaces. Other campaign-like descriptions are reviewed. The description's suffix is not compared with the transaction amount, which is independently validated. Quantity is not read.

Numeric amounts must be positive and exact to cents; text amounts use invariant digits and an optional decimal point with at most two fractional digits. Nonblank transaction IDs are grouped after whitespace normalization with case-sensitive comparison; their valid donation-line amounts are combined and count once. Missing IDs count per valid line. Conflicting or invalid cashiers, invalid donation amounts, and ambiguous descriptions invalidate the group. Individual amounts above $9,999,999,999,999.99 are rejected for review; cashier or grand totals above that limit abort publication to preserve cent precision. Missing cashier IDs are counted separately as a subset of qualifying lines requiring review. Blank, malformed, and campaign-like descriptions are surfaced when found.

Owner-approved duplicate rule (2026-12-06): identical qualifying rows with a nonblank transaction ID invalidate the entire donation group. The prepass compares all source `Value2` columns using type-tagged, length-prefixed signatures, not a lossy hash. Row numbers, formulas, and formatting are excluded; values are not normalized for this exact-row comparison. Every donation line in the affected group receives a duplicate-review reason. Distinct lines still combine; blank IDs remain per-line donations.

Cashier keys are trimmed and whitespace-normalized, compared case-sensitively, and sorted binary-ordinally. This avoids merging case-distinct identifiers; text IDs with leading zeros remain distinct. The `Cashier Donation Summary` contains cashier counts and dollar totals, grand totals, source-range rows scanned, donation lines identified, review records, qualifying lines missing a cashier, and reconciliation. It enforces:

```text
donations counted = sum(cashier counts)
donation lines identified = accepted donation lines + rejected donation lines
grand dollar total = sum(cashier dollar totals)
```

`Source rows scanned` is the number of row positions from row 2 through the last used source row; blank positions in that span are included. The review table provides source sheet, row, optional transaction ID, cashier ID, description, reason, and corrective action.

## Summary ownership and transaction behavior

An unmarked sheet is replaceable only when it has no values/formulas, tables, comments, shapes, charts, or merged cells, or when it matches the narrowly recognized legacy three-column cashier layout. Any other contents are refused. A generated sheet carries an owner marker, version, output boundary, and output fingerprint. Before refresh, the macro validates the marker, expected headings/sections, fingerprint, formulas, and content outside the owned region; it also refuses protection, merged cells, tables, notes, threaded comments, hyperlinks, pivot tables, external query tables, data validation, conditional formatting, sheet-level names other than unchanged owned print settings, shapes/charts, or an existing `_DCCRecovery`/`_DCCWorking` sheet. If threaded comments cannot be inspected on the installed Excel version, replacement is refused. These guards and their compatibility are not yet verified in desktop Excel and do not establish coverage of every possible Excel object.

The fingerprint uses integer-valued Double arithmetic for its rolling remainder rather than VBA's `Mod` operator, whose integer coercion can overflow on the intermediate value. This preserves the existing fingerprint algorithm and ownership checks.

The new output is written and validated on `_DCCWorking` before publication. The previous summary itself is renamed `_DCCRecovery`; it is not copied. The working sheet is then published under the summary name, and recovery is deleted only after publication. On failure, the macro moves incomplete output aside and restores the previous summary. If rollback fails, recovery information remains and the macro reports incomplete recovery without claiming success. If cleanup or Excel-setting restoration fails after the validated summary is published, the macro reports a warning and asks the user not to save until review.

Only the summary output sheet is modified. Transaction values, formulas, formats, and unrelated sheets are read-only to the macro. It never saves or closes the campaign workbook. It captures the actual initial values of `ScreenUpdating`, `EnableEvents`, `Calculation`, and `DisplayAlerts`, then restores them on success, cancellation, and failure.

## Embedded VBA boundary

The synchronizer expands the standard module stream when necessary by extending its compound-file FAT chain, within the existing FAT-sector capacity. It rejects unsupported compound-file layouts and verifies the updated `.xlsm` ZIP, module path/stream, and extracted source. It does not regenerate or validate compiled VBA P-code. Actual compile, button operation, data-preservation, rollback, and test-report evidence must come from the dedicated desktop Excel workflow.

## Independent reference model

`tests/donation_reference.py` implements the documented counting rules independently in Python using synthetic immutable input records and `Decimal` currency arithmetic. It covers normalized text, qualification, cashier identity, transaction grouping, invalid groups, and reconciliation. The model is a separate correctness oracle for test cases; it neither invokes nor emulates Excel/VBA. Desktop integration evidence must still compare the production macro's results with expected outputs.
