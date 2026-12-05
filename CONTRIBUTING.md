# Contributing

This repository maintains an Excel/VBA Foodbank Donation Counter. Do not replace it with a different application or change its business rules without explicit owner approval.

## Local checks

Use Python 3.11 or newer in a virtual environment:

```text
python -m pip install -r tests/requirements-excel.txt
python -m unittest discover -s tests -p "test_*.py" -v
```

These checks validate workbook packages and the independent Python reference model. They do not compile or execute VBA.

## VBA changes

`Foodbank_Donation_Counter.bas` is authoritative. After changing it, run:

```text
python scripts/sync_embedded_vba.py
python -m unittest discover -s tests -p "test_*.py" -v
```

Include the synchronized `.xlsm` in the same change. The synchronizer does not compile VBA or verify runtime behavior. Record desktop Excel evidence separately; never imply that package checks substitute for it.

Use synthetic data only. Do not commit real campaign records, employee/cashier identifiers, secrets, or private workbooks. Do not save or distribute an operational campaign workbook as a test fixture.

## Pull requests

Keep changes focused and preserve the documented summary and data-preservation requirements. Report tests that were not run and why. A passing CI run does not approve a production release; follow `docs/RELEASE_CHECKLIST.md`.
