# Excel integration tests

The **Excel Integration Tests** workflow runs the embedded donation-counter macro in desktop Microsoft Excel. It is manually triggered from **Actions** and requires a dedicated self-hosted Windows runner labeled `self-hosted`, `windows`, and `excel`.

The runner must have licensed, activated desktop Excel, an interactive Windows session, and Excel's **Trust access to the VBA project object model** enabled. Keep this runner dedicated to trusted repository workflows: the VBA Devkit can dismiss dialogs and terminate an unresponsive Excel process. Do not use it for untrusted pull-request code or while a user has unsaved Excel work open.

The workflow uses the Excel VBA Devkit pinned to commit `0e2270108cc5e8e917d3d21bb7b602a3f9c78ff2`, with Python dependencies pinned in `requirements-excel.txt`. It copies both workbooks into the runner's temporary directory, opens the campaign copy and invokes the macro through the dashboard button's assigned action. The test checks the baseline summary, repeatability, a donation appended after blank rows (including a quantity-2 line), cashier reassignment, invalid-record reporting, 10,000 synthetic appended donations, and preservation of the original transaction cells. It closes the campaign copy without saving; the workflow uploads its log/report and removes the temporary workbook copies.

Test output and the Devkit JSON report are uploaded as the `excel-integration-results` artifact. This workflow has not been run from this session, and this session cannot inspect whether the repository already has a matching runner.

## VBA source module

`Foodbank_Donation_Counter.bas` is the readable, exportable VBA module containing `UpdateCashierDonationCounts`. The `.xlsm` already contains this macro; the `.bas` file is provided for inspection or manual VBA-editor import and is not a launcher.
