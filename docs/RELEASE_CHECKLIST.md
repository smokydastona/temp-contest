# Release checklist

The solution is **not production-ready** until every desktop Excel item below is completed and the report is reviewed.

- [ ] Confirm a dedicated Windows self-hosted runner is online with labels `self-hosted`, `windows`, and `excel`.
- [ ] Confirm licensed, activated desktop Microsoft Excel and an interactive Windows session on that runner.
- [ ] Configure Excel Trust Center programmatic access to the VBA project object model for the test harness; do not disable macro security globally.
- [ ] Confirm the workflow uses disposable workbook copies and the runner is not handling untrusted pull-request code or user workbooks.
- [ ] Manually dispatch **Excel Integration Tests** from GitHub Actions.
- [ ] Confirm successful desktop Excel open/compile and execution through the assigned **UPDATE DONATION COUNTS** button.
- [ ] Review the uploaded `excel-integration-results` report and log; confirm 10,000 records, quantity handling, reconciliation, invalid-row reasons/corrections, repeatability, and source preservation all pass.
- [ ] Record the run URL, report outcome, Excel version, and runner identity in the release evidence.
- [ ] Only then approve production use and communicate that the solution has been desktop-Excel verified.

Current state: package checks pass, but runner access is unavailable and there is no integration run. Do not mark the release complete.
