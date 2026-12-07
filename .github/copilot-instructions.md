# Foodbank Donation Counter

Preserve the Excel/VBA application; do not replace it with a web platform.

- `Foodbank_Donation_Counter.bas` at the repository root is authoritative. Do not move it or create another source copy.
- Keep it identical to the `.xlsm` embedded source except line endings. After VBA edits, run `python scripts/sync_embedded_vba.py`, then `python -m unittest discover -s tests -p "test_*.py" -v`.
- Do not save production `.xlsm` files through openpyxl or pandas. Use the existing synchronizer for VBA edits; package tests do not prove compilation.
- Summary fields are cashier ID, donation count, and donation dollar total. Distinct lines sharing a nonblank transaction ID combine amounts and count once. Exact duplicate qualifying rows invalidate that entire group for review. Blank IDs count per qualifying line.
- Never automatically save or modify original campaign data. Use synthetic disposable copies for tests.

## Desktop execution

The current harness requires licensed, activated Windows desktop Excel and a dedicated isolated interactive account. Linux, phones, and Excel Online cannot execute this harness. macOS is not supported by its Windows COM implementation.

Install the declared dependencies from `tests/requirements-excel.txt` if missing. Obtain the Excel VBA Devkit at the pinned commit specified in `.github/workflows/excel-integration.yml`, then run from the repository root:

```text
python tools/run_integration_suite.py --devkit-root PATH_TO_DEVKIT --report-directory PATH_TO_NEW_REPORT_DIRECTORY
```

Inspect the JSON printed by the command, its exit code, and the retained logs/reports. `not_run`, failed tests, skipped tests, and `action_required` are not successes. The CLI checks source synchronization before desktop execution and instruments disposable control copies only. Its Devkit watchdog handles dialogs and time budgets; an outer process timeout is not proof that Excel exited.

`DisplayAlerts=False` does not suppress VBA `MsgBox`. Do not add test hooks to production or automatically alter Trust Center. Test-only project access must be configured by the owner on the isolated account. Never run untrusted pull-request code on the privileged runner.

Calling a button's `OnAction` through `Application.Run` is not a physical click. Production-artifact compilation, physical-button acceptance, recovery-path evidence, and release protections remain separate mandatory gates.
