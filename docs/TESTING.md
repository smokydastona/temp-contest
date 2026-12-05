# Testing

## Local package checks

Install the pinned dependencies and run:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

These standard-library/oletools checks verify ZIP integrity, the campaign workbook's sheet structure, the counter workbook's embedded VBA source, and its single button caption and macro assignment. They do not execute or compile VBA.

## Desktop Excel integration

The manually dispatched **Excel Integration Tests** workflow uses a dedicated Windows runner with activated desktop Excel and the `self-hosted`, `windows`, and `excel` labels. It checks the assigned button, baseline and repeated refreshes, appending below blank rows, cashier changes, invalid amount review, zero/negative exclusion and correction, a one-record scalar range, an empty donation dataset, protected-output failure handling, restoration of Excel application settings, quantity greater than one, 10,000 synthetic records, summary reconciliation, and preservation of original source values, formulas, number formats, sheet names, and order.

The test macro opens disposable copies and closes the campaign copy without saving. The workflow uploads `excel-integration-report.json` and the run log as `excel-integration-results`, then removes its temporary workbook copies. Review the uploaded report and log; a green workflow result alone is not a release approval.

The runner must be dedicated to trusted manual workflow runs, have a logged-in interactive Windows desktop session, and use licensed, activated Excel. Configure **Trust access to the VBA project object model** for the test harness as required by the Devkit. Do not use this runner for untrusted pull requests or while a user has unsaved Excel work open. Never disable macro security globally.

## Current evidence

The local package/source tests pass. No Excel integration run is recorded, and runner enumeration is denied to this session. The VBA has not been compiled or executed in desktop Excel; see the release checklist before describing the product as verified.
