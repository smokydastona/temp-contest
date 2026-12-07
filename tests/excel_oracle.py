"""Generate synthetic fixtures and compare desktop Excel VBA output with the oracle."""

from __future__ import annotations

import argparse
import json
import os
import random
import shutil
import subprocess
import sys
import traceback
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook

from donation_reference import DONATION_DESCRIPTION, ExcelError, SourceRow, calculate

HEADERS = ("Cashier", "Item Description", "Subtotal of Transactions $", "Transaction ID", "Items Quantity", "Extra")
SOURCE_NAME = "En - Holiday Foodbank Campaign.xlsx"
SUMMARY_NAME = "Cashier Donation Summary"
ROOT = Path(__file__).resolve().parents[1]


def nonnegative_integer(value: object, label: str) -> int:
    if isinstance(value, bool) or value is None:
        raise AssertionError(f"Invalid {label}: {value!r}")
    try:
        number = Decimal(str(value))
    except (InvalidOperation, ValueError) as exc:
        raise AssertionError(f"Invalid {label}: {value!r}") from exc
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        raise AssertionError(f"Invalid {label}: {value!r}")
    return int(number)


def money(value: object) -> str:
    if isinstance(value, bool) or value is None:
        raise AssertionError(f"Invalid dollar amount: {value!r}")
    try:
        amount = Decimal(str(value))
    except (InvalidOperation, ValueError) as exc:
        raise AssertionError(f"Invalid dollar amount: {value!r}") from exc
    if not amount.is_finite() or amount < 0 or amount * 100 != (amount * 100).to_integral_value():
        raise AssertionError(f"Invalid dollar amount: {value!r}")
    return str(amount.quantize(Decimal("0.01")))


def fixtures() -> dict[str, list[tuple]]:
    d = DONATION_DESCRIPTION
    return {
        "single": [("A", d, 2.5, "T1", 2, None)],
        "no_cashier": [(None, d, 1, "", 1, None)],
        "grouped": [
            ("A", d, 2, "T1", 1, None),
            ("A", d + " $5", 3.25, "T1", 1, None),
            ("B", d, 0.25, "", 3, None),
            ("B", d, 0.25, "", 3, None),
        ],
        "duplicates": [
            ("A", d, 5, "T1", 1, None),
            ("A", d, 5, "T1", 1, None),
            ("A", d, 2, "T1", 1, None),
            ("A", d, 1, "T2", 1, None),
        ],
        "invalid": [
            ("A", d, 1, "T1", 1, None),
            ("B", d, 2, "T1", 1, None),
            ("C", d, 0, "T2", 1, None),
            ("D", d, 1.234, "T3", 1, None),
            ("E", d + " Drive", 1, "", 1, None),
            (None, d, 3, "", 1, None),
        ],
        "error_values": [
            ("A", d, 4, "T1", 1, ExcelError("#N/A")),
            ("A", d, 4, "T1", 1, ExcelError("#N/A")),
            ("B", d, ExcelError("#DIV/0!"), "T2", 1, None),
            (ExcelError("#VALUE!"), d, 1, "", 1, None),
        ],
        "generated_150_groups": generated_fixture(),
    }


def generated_fixture() -> list[tuple]:
    """Return a seeded, varied differential fixture with 150 transaction cases."""
    rng = random.Random(20261207)
    rows: list[tuple] = []
    for index in range(150):
        description = DONATION_DESCRIPTION
        transaction_id = f"GENERATED-{index:03d}"
        cashier = f"C-{rng.randrange(1, 13):02d}"
        first_amount = Decimal(rng.randrange(1, 10001)) / 100
        second_amount = Decimal(rng.randrange(1, 10001)) / 100
        variant = index % 10
        if variant == 0:
            rows.append((cashier, description, first_amount, transaction_id, 1, None))
        elif variant == 1:
            rows.extend(
                (
                    (cashier, description, first_amount, transaction_id, 1, None),
                    (cashier, f"{description} $5", second_amount, transaction_id, 2, "line-2"),
                )
            )
        elif variant == 2:
            duplicate = (cashier, description, first_amount, transaction_id, 1, "same")
            rows.extend(
                (
                    duplicate,
                    duplicate,
                    (cashier, description, second_amount, transaction_id, 2, "distinct"),
                )
            )
        elif variant == 3:
            rows.extend(
                (
                    (cashier, description, first_amount, transaction_id, 1, None),
                    (
                        f"C-{rng.randrange(13, 25):02d}",
                        description,
                        second_amount,
                        transaction_id,
                        1,
                        None,
                    ),
                )
            )
        elif variant == 4:
            rows.extend(
                (
                    (cashier, description, first_amount, transaction_id, 1, None),
                    (cashier, description, "1.005", transaction_id, 1, None),
                )
            )
        elif variant == 5:
            rows.extend(
                (
                    (cashier, description, first_amount, "", 1, None),
                    (cashier, description, second_amount, None, 2, None),
                )
            )
        elif variant == 6:
            rows.append((None, description, first_amount, "", 1, None))
        elif variant == 7:
            rows.append((cashier, f"{description} Drive", first_amount, "", 1, None))
        elif variant == 8:
            rows.append(
                (cashier, description, ExcelError("#DIV/0!"), transaction_id, 1, None)
            )
        else:
            rows.extend(
                (
                    (cashier, description, first_amount, transaction_id, 1, ExcelError("#N/A")),
                    (cashier, description, second_amount, transaction_id, 2, "distinct"),
                )
            )
    return rows


def create_fixture(path: Path, rows: list[tuple]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Prioritization"
    ws.append(HEADERS)
    for row in rows:
        ws.append([value.code if isinstance(value, ExcelError) else value for value in row])
        for cell, value in zip(ws[ws.max_row], row):
            if isinstance(value, ExcelError):
                cell.data_type = "e"
    wb.create_sheet(SUMMARY_NAME)
    wb.create_sheet("Unrelated")["A1"] = "synthetic preservation marker"
    wb.save(path)
    wb.close()


def expected_output(rows: list[tuple]) -> dict:
    result = calculate(
        SourceRow(i, cashier, description, amount, transaction_id, quantity, (extra,))
        for i, (cashier, description, amount, transaction_id, quantity, extra)
        in enumerate(rows, start=2)
    )
    return {
        "cashiers": {
            cashier: {"count": count, "amount": str(result.amounts[cashier])}
            for cashier, count in result.counts.items()
        },
        "donations": result.donations_counted,
        "amount": str(sum(result.amounts.values(), Decimal("0")).quantize(Decimal("0.01"))),
        "lines": result.donation_lines,
        "missing_cashier": result.missing_cashier_lines,
        "reviews": [
            {"row": review.row_number, "transaction_id": review.transaction_id,
             "cashier": review.cashier, "description": review.description, "reason": review.reason}
            for review in result.reviews
        ],
    }


def extract_output(path: Path, source_path: Path) -> dict:
    wb = load_workbook(path, data_only=False)
    original = load_workbook(source_path, data_only=False)
    try:
        source = wb["Prioritization"]
        before = original["Prioritization"]
        if list(source.values) != list(before.values):
            raise AssertionError("Source transaction values changed.")
        if wb["Unrelated"]["A1"].value != "synthetic preservation marker":
            raise AssertionError("Unrelated worksheet marker changed.")
        if "_DCCWorking" in wb.sheetnames or "_DCCRecovery" in wb.sheetnames:
            raise AssertionError("Working or recovery sheet remains.")
        ws = wb[SUMMARY_NAME]
        if [ws.cell(1, col).value for col in range(1, 4)] != [
            "Cashier ID", "Number of Donations", "Total Donations ($)"
        ]:
            raise AssertionError("Unexpected summary headings.")
        if ws["J1"].value != "Foodbank Donation Counter Output" or str(ws["J2"].value) != "3":
            raise AssertionError("Missing or unexpected ownership marker.")
        if ws["J3"].value is None or not isinstance(ws["J4"].value, (int, float)):
            raise AssertionError("Missing fingerprint or ownership boundary.")
        total_row = next((r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == "Grand Total"), None)
        if total_row is None:
            raise AssertionError("Grand Total row missing.")
        cashiers = {}
        for row in range(2, total_row):
            raw_cashier = ws.cell(row, 1).value
            if not isinstance(raw_cashier, str) or not raw_cashier:
                raise AssertionError("Invalid cashier identifier.")
            cashier = raw_cashier
            if cashier in cashiers:
                raise AssertionError(f"Duplicate cashier in summary: {cashier}")
            cashiers[cashier] = {
                "count": nonnegative_integer(ws.cell(row, 2).value, "cashier count"),
                "amount": money(ws.cell(row, 3).value),
            }
        review_count = nonnegative_integer(ws["E6"].value, "review count")
        review_title = next(
            (r for r in range(total_row + 1, ws.max_row + 1)
             if ws.cell(r, 1).value == "Records Requiring Review"),
            None,
        )
        if review_title is None:
            raise AssertionError("Review section is missing.")
        review_start = review_title + 2
        for row in range(review_start, review_start + review_count):
            if ws.cell(row, 1).value != "Prioritization" or not ws.cell(row, 6).value:
                raise AssertionError("Review record is missing its source or reason.")
        reviews = [
            {
                "row": nonnegative_integer(ws.cell(row, 2).value, "review row"),
                "transaction_id": ws.cell(row, 3).value or "",
                "cashier": ws.cell(row, 4).value or "",
                "description": ws.cell(row, 5).value or "",
                "reason": ws.cell(row, 6).value,
            }
            for row in range(review_start, review_start + review_count)
        ]
        donations = nonnegative_integer(ws.cell(total_row, 2).value, "donation count")
        if (nonnegative_integer(ws["E4"].value, "reported donation count") != donations
                or nonnegative_integer(ws["E5"].value, "reported cashier count") != len(cashiers)
                or nonnegative_integer(ws["E8"].value, "reconciliation count") != donations):
            raise AssertionError("Summary reconciliation fields disagree.")
        return {
            "cashiers": cashiers,
            "donations": donations,
            "amount": money(ws.cell(total_row, 3).value),
            "lines": nonnegative_integer(ws["E3"].value, "donation lines"),
            "missing_cashier": nonnegative_integer(ws["E7"].value, "missing cashier count"),
            "reviews": reviews,
        }
    finally:
        original.close()
        wb.close()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--directory", type=Path, required=True)
    parser.add_argument("--instrumented-workbook", type=Path, required=True)
    parser.add_argument("--devkit-runner", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--log", type=Path, required=True)
    args = parser.parse_args()
    args.directory.mkdir(parents=True, exist_ok=True)
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.log.parent.mkdir(parents=True, exist_ok=True)
    started = datetime.now(timezone.utc).isoformat()
    cases = []
    with args.log.open("w", encoding="utf-8") as log:
        for name, rows in fixtures().items():
            case = {"name": name, "outcome": "failed"}
            cases.append(case)
            try:
                directory = args.directory / name
                directory.mkdir(exist_ok=False)
                source = directory / SOURCE_NAME
                workbook = directory / "Foodbank_Donation_Counter-test.xlsm"
                create_fixture(source, rows)
                shutil.copyfile(args.instrumented_workbook, workbook)
                completed = subprocess.run(
                    [sys.executable, str(args.devkit_runner), "--workbook", str(workbook),
                     "--code", f"DonationOracle={ROOT / 'tests/vba/DonationCounterOracle.bas'}",
                     "--run", "RunDonationOracleCase", "--expect", "cell:Dashboard!C14=PASS",
                     "--report", str(directory / "devkit-report.json"), "--cleanup", "--ascii"],
                    capture_output=True, text=True, encoding="utf-8", errors="replace",
                    timeout=300, check=False,
                )
                log.write(f"=== {name} ===\n{completed.stdout}\n{completed.stderr}\n")
                log.flush()
                if completed.returncode:
                    raise RuntimeError(f"Desktop runner exited {completed.returncode}; see log.")
                expected = expected_output(rows)
                actual = extract_output(directory / "oracle-result.xlsx", source)
                if actual != expected:
                    case["expected"] = expected
                    case["actual"] = actual
                    raise AssertionError("Desktop output differs from the Python oracle.")
                case["outcome"] = "passed"
            except Exception:
                case["error"] = traceback.format_exc()
                log.write(case["error"] + "\n")
                log.flush()
    report = {
        "scope": "instrumented disposable workbook, synthetic data; not a physical button click",
        "commit_sha": os.environ.get("GITHUB_SHA"),
        "started_utc": started,
        "finished_utc": datetime.now(timezone.utc).isoformat(),
        "outcome": "failed" if any(case["outcome"] != "passed" for case in cases) else "passed",
        "skipped_tests": [],
        "cases": cases,
    }
    args.report.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    return int(any(case["outcome"] != "passed" for case in cases))


if __name__ == "__main__":
    raise SystemExit(main())
