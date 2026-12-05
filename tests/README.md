# Excel integration tests

**Hard requirement:** The summary must display each cashier ID, the total number of donations for that cashier, and the total donation dollar value for that cashier. The integration cases cover these fields but have not yet been verified in desktop Excel.

The campaign workbook in this repository is a synthetic fixture with 5,000 mock transactions and 250 mock cashiers, not real employee or transaction data.

Run local package checks with `python -m pip install -r tests/requirements-excel.txt` and `python -m unittest discover -s tests -p "test_*.py" -v`. They validate package integrity, required summary headings, button assignment, and synchronization of embedded source with `Foodbank_Donation_Counter.bas`. They do not compile or execute VBA.

The same suite runs an independent Python reference model in `tests/donation_reference.py` against synthetic transaction cases. It verifies counts, dollar totals, normalization, transaction grouping, invalid groups, and reconciliation without reproducing the VBA implementation. It does not itself compare results with desktop Excel output.

The **Excel Integration Tests** workflow is manually triggered and requires a dedicated self-hosted Windows runner labeled `self-hosted`, `windows`, and `excel`. It verifies Excel COM startup and an activated Office license. The runner must have an interactive Windows session. Configure Excel's **Trust access to the VBA project object model** only if required by the harness. Do not disable macro security globally, run untrusted pull-request code, or use the runner while a user has unsaved Excel work open.

The workflow pins third-party actions and the Excel VBA Devkit commit, then copies workbooks into a unique runner temporary directory. It instruments only the disposable control copy for confirmation and failure injection; the checked-in production module has no test controls. The harness checks the button assignment and invokes its macro with `Application.Run`, not a physical click. It derives expected counts and checks numbered workbook identity/ambiguity, dollar-suffixed description qualification, round-ups, quantity behavior, cashier identity, invalid/corrected records, cancellation, repeatability, output collisions, failure stages/rollback, data preservation, and large synthetic datasets. Workbook copies are closed without saving. A separate manual button acceptance test of the production artifact is required; see `docs/TESTING.md`.

The Devkit JSON report, human-readable log, and run metadata are uploaded as `excel-integration-results`, including commit, run URL, OS/Excel versions, runner, and timestamps. Review all artifacts before release. A green workflow alone is not approval.

If desktop preflight or execution does not produce a test report, the workflow creates a machine-readable `not_run` report with the reason and a human-readable fallback log before uploading artifacts. A run awaiting maintainer approval has no jobs, report, or test evidence until it is approved and executed.

`Foodbank_Donation_Counter.bas` is authoritative. Run `python scripts/sync_embedded_vba.py` after edits, then run package checks. Synchronization does not compile VBA or validate P-code. Actual desktop Excel compilation and execution remain mandatory release gates.
