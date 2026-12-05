# Testing

The checked-in campaign workbook contains only mock data for testing: 5,000 synthetic transactions and 250 synthetic cashiers. Never use real employee or transaction data as a public test fixture.

## Local package checks

Install dependencies and run:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

These checks verify ZIP integrity, workbook sheet structure, the blank count-summary template, embedded VBA source, the count-only output contract, and the button caption/action. They do not compile or execute VBA.

## Desktop Excel integration

The manually dispatched **Excel Integration Tests** workflow requires a self-hosted Windows runner labeled `self-hosted`, `windows`, and `excel`, with licensed/activated desktop Excel and an interactive session. It verifies Excel COM startup and an activated Office license, creates disposable workbook copies, and records the commit SHA, workflow run URL, Windows/Excel versions, runner name, and start/finish times.

The VBA harness uses the actual assigned button and independently computes expected counts from the source sheet. It covers dollar-suffixed and near-match descriptions, round-ups, numbered filenames and ambiguous matching workbooks; whitespace and cashier identity; missing cashier and invalid amounts; quantity handling; repeated execution; appended rows after gaps; corrections; wrong headers; cancellation; unrelated summary collisions; staged failure/rollback; source-data preservation; and large synthetic loads. Workbook copies are closed without saving. Test controls are enabled only when the control workbook filename contains `-test`.

The workflow retains the Devkit JSON report, human-readable log, and run metadata as an artifact even on failure. Review all three. Do not run this workflow on untrusted pull requests or while a user has unsaved Excel work open. Configure **Trust access to the VBA project object model** only in the dedicated test environment if the harness requires it; do not disable macro security globally or modify Trust Center settings automatically.

## Evidence boundary

Local package tests establish structural facts only. A passing static test is not evidence that VBA compiles or that functional, preservation, dialog, rollback, performance, or failure-recovery behavior works. This environment has no desktop Excel; no successful integration run or reviewed report is available. See `docs/RELEASE_CHECKLIST.md`.

## VBA source module

`Foodbank_Donation_Counter.bas` is authoritative. After changing it, run `python scripts/sync_embedded_vba.py`, then rerun the local package tests. The synchronizer preserves workbook package parts and button assignment but does not compile VBA or validate P-code.
