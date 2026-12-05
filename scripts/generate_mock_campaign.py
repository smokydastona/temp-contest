#!/usr/bin/env python3
"""Generate the public campaign workbook using synthetic data only."""

import argparse
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.packaging.core import DocumentProperties
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "En - Holiday Foodbank Campaign.xlsx"
ROW_COUNT = 5000
CASHIER_COUNT = 250
HEADERS = (
    "Store", "Date", "Time ", "Cashier", "Reg #", "UPC", "Item Description",
    "Items Quantity", "Subtotal of Transactions $", "Applied Filters",
    "Transaction ID", "Data Classification",
)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--force", action="store_true", help="Replace the existing campaign workbook.")
    args = parser.parse_args()
    if OUTPUT.exists() and not args.force:
        parser.error(f"{OUTPUT.name} already exists; use --force to replace it.")

    workbook = Workbook()
    workbook.properties = DocumentProperties(
        creator="Foodbank Donation Counter",
        title="Synthetic foodbank campaign test data",
        description="Mock data for testing only; no real transactions or employees.",
        created=datetime(2026, 1, 1),
        modified=datetime(2026, 1, 1),
    )
    sheet = workbook.active
    sheet.title = "Prioritization"
    sheet.append(HEADERS)
    sheet.freeze_panes = "A2"

    amounts = (0.01, 0.25, 0.5, 1, 2, 5, 10, 25)
    descriptions = (
        "Holiday Food Bank Donation",
        "Holiday Food Bank Donation $2",
        "Holiday Food Bank Donation $5",
        "Holiday Food Bank Donation $10",
        "Holiday Food Bank Donation $0.25",
    )
    for index in range(ROW_COUNT):
        day = datetime(2026, 1, 1) + timedelta(days=index % 365)
        minute = index % (24 * 60)
        description_index = index % len(descriptions)
        amount = (
            amounts[index % len(amounts)]
            if description_index == 0
            else (2, 5, 10, 0.25)[description_index - 1]
        )
        sheet.append((
            "MOCK STORE - TEST ONLY",
            day,
            f"{minute // 60:02d}:{minute % 60:02d}",
            f"MOCK-CASHIER-{index % CASHIER_COUNT + 1:04d}",
            index % 8 + 1,
            f"MOCK-UPC-{index % 10 + 1:04d}",
            descriptions[description_index],
            index % 3 + 1,
            amount,
            "MOCK DATA - TEST ONLY",
            f"MOCK-TXN-{index + 1:06d}",
            "MOCK DATA - TEST ONLY",
        ))

    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in sheet.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "yyyy-mm-dd"
    for row in sheet.iter_rows(min_row=2, min_col=9, max_col=9):
        row[0].number_format = "0.00"
    for index, width in enumerate((25, 13, 10, 22, 10, 18, 35, 18, 25, 25, 22, 25), 1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    workbook.create_sheet("Cashier Donation Summary")
    workbook.save(OUTPUT)
    print(f"Generated {ROW_COUNT} mock transactions for {CASHIER_COUNT} mock cashiers in {OUTPUT.name}.")


if __name__ == "__main__":
    main()
