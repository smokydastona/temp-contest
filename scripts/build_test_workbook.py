#!/usr/bin/env python3
"""Instrument a disposable workbook copy for Excel integration tests."""

from __future__ import annotations

import argparse
import re
import tempfile
from pathlib import Path

from scripts.sync_embedded_vba import synchronize

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "Foodbank_Donation_Counter.bas"
HOOKS = ROOT / "tests" / "vba" / "DonationCounterTestHooks.bas"


def instrument(source: str, hooks: str) -> str:
    def replace_once(old: str, new: str) -> None:
        nonlocal source
        if source.count(old) != 1:
            raise ValueError(f"Expected exactly one instrumentation anchor: {old!r}")
        source = source.replace(old, new, 1)

    confirmation = (
        '    confirmed = MsgBox(confirmationText, vbYesNo Or vbQuestion Or vbDefaultButton2, _\n'
        '                       "Confirm donation-count update")'
    )
    replace_once(
        confirmation,
        "    If IsTestCancellationRequested() Then\n"
        "        confirmed = vbNo\n"
        "    ElseIf IsTestConfirmationRequested() Then\n"
        "        confirmed = vbYes\n"
        "    Else\n" + confirmation + "\n    End If",
    )
    message_pattern = re.compile(r"(?m)^([ \t]*)MsgBox(?:[^\n]*_[ \t]*\n)*[^\n]*")
    messages = list(message_pattern.finditer(source))
    if len(messages) != 6:
        raise ValueError(f"Expected six standalone message boxes, found {len(messages)}.")
    source = message_pattern.sub(
        lambda match: (
            f"{match.group(1)}If Not IsTestConfirmationRequested() And "
            "Not IsTestCancellationRequested() Then\n"
            f"{match.group(0)}\n{match.group(1)}End If"
        ),
        source,
    )
    for anchor, stage in (
        ('    working.Name = WORKING_SHEET\n', "AfterWorkingSheet"),
        ('    If Not ValidateOwnedSummary(working, validationFailure) Then\n', "AfterFormatting"),
        ('    hasBackup = True\n', "AfterBackupRename"),
        ('    Set backup = sourceBook.Worksheets(BACKUP_SHEET)\n', "BeforeBackupCleanup"),
        ('    backup.Delete\n', "DuringBackupDelete"),
    ):
        if stage == "AfterWorkingSheet" or stage == "AfterBackupRename":
            replace_once(anchor, anchor + f'    MaybeFailAtTestPoint "{stage}"\n')
        else:
            replace_once(anchor, f'    MaybeFailAtTestPoint "{stage}"\n' + anchor)

    replace_once(
        '    If existingSummary Is Nothing Then\n        working.Name = SUMMARY_SHEET\n',
        '    MaybeFailAtTestPoint "AfterValidation"\n'
        '    MaybeFailAtTestPoint "AfterOutputWrite"\n\n'
        '    If existingSummary Is Nothing Then\n        working.Name = SUMMARY_SHEET\n',
    )
    replace_once(
        '    published = True\n\n    Application.DisplayAlerts = False\n',
        '    published = True\n    MaybeFailAtTestPoint "AfterSummaryPublish"\n\n'
        '    Application.DisplayAlerts = False\n',
    )
    replace_once(
        '        .PrintTitleRows = "$1:$1"\n    End With\nEnd Sub',
        '        .PrintTitleRows = "$1:$1"\n    End With\n'
        '    MaybeFailAtTestPoint "DuringFormatting"\nEnd Sub',
    )
    replace_once(
        "    If hasBackup Then\n        If published Then\n",
        "    If hasBackup Then\n"
        '        If IsTestFailureRequested("Rollback") Then\n'
        '            AppendReason rollbackError, "Injected rollback failure; the previous summary remains available as \'" & _\n'
        '                                         BACKUP_SHEET & "\'."\n'
        "        ElseIf published Then\n",
    )
    replace_once(
        "    RestoreApplicationState = failures\n",
        '    If CStr(ThisWorkbook.Worksheets(DASHBOARD_SHEET).Range("J17").Value2) = "FAIL_RESTORE" Then\n'
        '        AppendReason failures, "ScreenUpdating could not be restored: injected test failure."\n'
        "    End If\n"
        "    RestoreApplicationState = failures\n",
    )
    return source.rstrip() + "\n\n" + hooks.strip() + "\n"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    args = parser.parse_args()
    workbook = args.workbook.resolve(strict=True)
    if not workbook.name.lower().endswith("-test.xlsm") or workbook == (ROOT / "Foodbank_Donation_Counter.xlsm").resolve():
        raise ValueError("Instrumentation requires a disposable *-test.xlsm workbook copy.")
    source = instrument(SOURCE.read_text(encoding="cp1252"), HOOKS.read_text(encoding="cp1252"))
    with tempfile.TemporaryDirectory(dir=workbook.parent) as temp_dir:
        test_source = Path(temp_dir) / "instrumented.bas"
        test_source.write_text(source, encoding="cp1252", newline="\n")
        synchronize(workbook, test_source)


if __name__ == "__main__":
    main()
