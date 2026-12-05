# Excel integration tests

Run the local package checks with `python -m pip install -r tests/requirements-excel.txt` followed by `python -m unittest discover -s tests -p "test_*.py" -v`. They validate workbook ZIP integrity, sheet structure, the embedded VBA source versus `Foodbank_Donation_Counter.bas`, and the counter button caption/action. They do not compile or execute VBA.

The **Excel Integration Tests** workflow runs the macro in desktop Microsoft Excel. It is manually triggered from **Actions** and requires a dedicated self-hosted Windows runner labeled `self-hosted`, `windows`, and `excel`. The runner must have licensed, activated desktop Excel, an interactive Windows session, and Excel's **Trust access to the VBA project object model** enabled for the test harness. Keep this runner dedicated to trusted manual workflow runs: the VBA Devkit can dismiss dialogs and terminate an unresponsive Excel process. Do not use it for untrusted pull-request code or while a user has unsaved Excel work open. Never disable macro security globally.

The workflow uses the Excel VBA Devkit pinned to commit `0e2270108cc5e8e917d3d21bb7b602a3f9c78ff2`, with Python dependencies pinned in `requirements-excel.txt`. It first runs the package checks, then copies both workbooks into the runner's temporary directory and invokes the macro through the assigned button action. The integration harness checks baseline results, repeatability, appending below blank rows, cashier changes, amount correction and review reasons, zero/negative exclusion, quantity greater than one, 10,000 synthetic donations, a one-record scalar source range, an empty donation dataset, protected-summary failure handling and application-setting restoration, and preservation of original source values, formulas, number formats, worksheet names, and order. The campaign copy is closed without saving.

The Devkit JSON report and test log are uploaded as the `excel-integration-results` artifact. Review both before release. This workflow has no recorded run, and runner enumeration is denied to this session.

## VBA source module

`Foodbank_Donation_Counter.bas` is the readable, exportable VBA module containing `UpdateCashierDonationCounts`. Run `python scripts/sync_embedded_vba.py` to synchronize its source into the existing `.xlsm`; the script preserves the existing package and button assignment. It does not recompile or validate compiled VBA P-code. Actual desktop Excel compilation and execution remain mandatory release gates.
