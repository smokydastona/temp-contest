from __future__ import annotations

import random
import unittest
from decimal import Decimal

from donation_reference import (
    DONATION_DESCRIPTION,
    ExcelError,
    SourceRow,
    calculate,
)


def donation(
    row_number: int,
    cashier: object = "CASHIER-1",
    amount: object = 1,
    transaction_id: object = None,
    description: object = DONATION_DESCRIPTION,
    quantity: object = 1,
) -> SourceRow:
    return SourceRow(row_number, cashier, description, amount, transaction_id, quantity)


class DonationReferenceTests(unittest.TestCase):
    def test_repeated_transaction_counts_once_and_combines_all_dollar_values(self) -> None:
        result = calculate(
            [
                donation(2, amount=Decimal("2.00"), transaction_id="RECEIPT-1"),
                donation(
                    3,
                    amount="3.25",
                    transaction_id=" RECEIPT-1 ",
                    description=f"{DONATION_DESCRIPTION} $50",
                ),
            ]
        )

        self.assertEqual(result.counts, {"CASHIER-1": 1})
        self.assertEqual(result.amounts, {"CASHIER-1": Decimal("5.25")})
        self.assertEqual(result.donation_lines, 2)
        self.assertEqual(result.accepted_lines, 2)

    def test_description_amount_suffix_does_not_replace_transaction_amount(self) -> None:
        result = calculate(
            [donation(2, amount=Decimal("0.25"), description=f"{DONATION_DESCRIPTION} $10")]
        )

        self.assertEqual(result.amounts, {"CASHIER-1": Decimal("0.25")})

    def test_exact_duplicate_source_rows_reject_the_entire_transaction(self) -> None:
        row = donation(2, amount=5, transaction_id="DUPLICATE-EXPORT")
        rows = [
            row,
            SourceRow(3, row.cashier, row.description, row.amount, row.transaction_id),
            donation(4, amount=2, transaction_id="DUPLICATE-EXPORT"),
            donation(5, amount=3, transaction_id="VALID"),
        ]
        result = calculate(rows)

        self.assertEqual(result.counts, {"CASHIER-1": 1})
        self.assertEqual(result.amounts, {"CASHIER-1": Decimal("3.00")})
        self.assertEqual(result.rejected_lines, 3)
        self.assertEqual([review.row_number for review in result.reviews], [2, 3, 4])
        self.assertTrue(all("Duplicate source rows" in review.reason for review in result.reviews))
        reordered = calculate(reversed(rows))
        self.assertEqual(reordered.counts, result.counts)
        self.assertEqual(reordered.amounts, result.amounts)
        self.assertEqual(reordered.rejected_lines, result.rejected_lines)
        self.assertEqual(
            calculate([rows[0], rows[2], rows[3]]).amounts,
            {"CASHIER-1": Decimal("10.00")},
        )

    def test_duplicate_detection_distinguishes_all_columns_and_value_types(self) -> None:
        for rows in (
            [donation(2, amount=5, transaction_id="T"), donation(3, amount="5", transaction_id="T")],
            [donation(2, amount=5, transaction_id="T", quantity=1),
             donation(3, amount=5, transaction_id="T", quantity=2)],
            [SourceRow(2, "C", DONATION_DESCRIPTION, 5, "T", additional_values=("A",)),
             SourceRow(3, "C", DONATION_DESCRIPTION, 5, "T", additional_values=("B",))],
            [donation(2, amount=5, transaction_id=None), donation(3, amount=5, transaction_id=None)],
        ):
            with self.subTest(rows=rows):
                result = calculate(rows)
                self.assertEqual(sum(result.amounts.values()), Decimal("10.00"))
                self.assertEqual(result.reviews, [])

    def test_exact_duplicate_rows_with_excel_error_cells_are_reviewed(self) -> None:
        rows = [
            SourceRow(2, "CASHIER-1", DONATION_DESCRIPTION, 4, "ERROR-CELL-DUP",
                     additional_values=(ExcelError("#N/A"),)),
            SourceRow(3, "CASHIER-1", DONATION_DESCRIPTION, 4, "ERROR-CELL-DUP",
                     additional_values=(ExcelError("#N/A"),)),
        ]

        result = calculate(rows)

        self.assertEqual(result.counts, {})
        self.assertEqual(result.amounts, {})
        self.assertEqual(result.rejected_lines, 2)
        self.assertTrue(all("Duplicate source rows" in item.reason for item in result.reviews))

    def test_blank_transaction_ids_count_per_valid_line_and_quantity_is_irrelevant(self) -> None:
        result = calculate(
            [
                donation(2, amount=2, transaction_id="", quantity=2),
                donation(3, amount=2, transaction_id=None, quantity=99),
            ]
        )

        self.assertEqual(result.counts, {"CASHIER-1": 2})
        self.assertEqual(result.amounts, {"CASHIER-1": Decimal("4.00")})

    def test_cashier_normalization_preserves_leading_zero_and_case(self) -> None:
        result = calculate(
            [
                donation(2, cashier="  00123\t  Smith ", transaction_id="A"),
                donation(3, cashier="00123 Smith", transaction_id="B"),
                donation(4, cashier="00123 smith", transaction_id="C"),
            ]
        )

        self.assertEqual(
            result.counts,
            {"00123 Smith": 2, "00123 smith": 1},
        )

    def test_conflicting_cashiers_invalidate_the_whole_transaction(self) -> None:
        result = calculate(
            [
                donation(2, cashier="CASHIER-A", amount=2, transaction_id="CONFLICT"),
                donation(3, cashier="CASHIER-B", amount=3, transaction_id="CONFLICT"),
            ]
        )

        self.assertEqual(result.counts, {})
        self.assertEqual(result.amounts, {})
        self.assertEqual(result.rejected_lines, 2)

    def test_one_invalid_amount_rejects_every_donation_line_in_its_transaction(self) -> None:
        result = calculate(
            [
                donation(2, amount=4, transaction_id="BAD-AMOUNT"),
                donation(3, amount="1.005", transaction_id="BAD-AMOUNT"),
                donation(4, amount=2, transaction_id="GOOD-AMOUNT"),
            ]
        )

        self.assertEqual(result.counts, {"CASHIER-1": 1})
        self.assertEqual(result.amounts, {"CASHIER-1": Decimal("2.00")})
        self.assertEqual(result.rejected_lines, 2)

    def test_zero_negative_malformed_missing_and_error_amounts_are_rejected(self) -> None:
        invalid_amounts = (
            0,
            -1,
            "not-a-number",
            None,
            ExcelError("#DIV/0!"),
            "1.005",
            True,
        )
        result = calculate(
            [donation(index + 2, amount=value, transaction_id=f"BAD-{index}") for index, value in enumerate(invalid_amounts)]
        )

        self.assertEqual(result.counts, {})
        self.assertEqual(result.donation_lines, len(invalid_amounts))
        self.assertEqual(result.rejected_lines, len(invalid_amounts))

    def test_roundups_and_documented_dollar_suffixes_are_qualified(self) -> None:
        descriptions = (
            DONATION_DESCRIPTION,
            f"{DONATION_DESCRIPTION} $2",
            f"{DONATION_DESCRIPTION} $5",
            f"{DONATION_DESCRIPTION} $10",
            f"{DONATION_DESCRIPTION} $0.25",
            f"{DONATION_DESCRIPTION} $0.01",
        )
        result = calculate(
            [
                donation(i + 2, amount=Decimal("0.01"), transaction_id=f"ID-{i}", description=description)
                for i, description in enumerate(descriptions)
            ]
        )

        self.assertEqual(result.counts, {"CASHIER-1": 6})
        self.assertEqual(result.amounts, {"CASHIER-1": Decimal("0.06")})

    def test_nonqualifying_malformed_and_blank_descriptions_are_reviewed(self) -> None:
        result = calculate(
            [
                donation(2, description="Holiday Food Bank Donation Drive"),
                donation(3, description=""),
                donation(4, description=123),
                donation(5, description=ExcelError("#VALUE!")),
                donation(6, description=f"{DONATION_DESCRIPTION} $1.234"),
            ]
        )

        self.assertEqual(result.donation_lines, 0)
        self.assertEqual(len(result.reviews), 5)

    def test_review_reasons_distinguish_invalid_inputs(self) -> None:
        rows = [
            donation(2, cashier=None, amount=0),
            donation(3, cashier=ExcelError("#N/A"), amount=ExcelError("#DIV/0!")),
            donation(4, amount="1.005"),
            donation(5, amount=1.234),
            donation(6, cashier=None, description="ordinary item"),
            donation(7, cashier=None, description=ExcelError("#VALUE!")),
        ]
        result = calculate(rows)
        self.assertEqual(
            [(review.row_number, review.reason) for review in result.reviews],
            [
                (2, "Cashier identifier is blank. Donation amount must be greater than zero."),
                (3, "Cashier identifier contains an Excel error. Donation amount contains an Excel error."),
                (4, "Donation amount is malformed, not positive, or has fractions of a cent."),
                (5, "Donation amount has fractions of a cent."),
                (7, "Cashier identifier is blank. Item Description contains an Excel error."),
            ],
        )

    def test_empty_and_repeated_calculations_are_deterministic(self) -> None:
        self.assertEqual(calculate([]).counts, {})
        self.assertEqual(
            calculate([SourceRow(2, None, None, None, quantity=None)]).reviews,
            [],
        )
        rows = [
            donation(2, amount=1, transaction_id="A"),
            donation(3, amount=2, transaction_id="A"),
            donation(4, amount=3, transaction_id=None),
        ]

        first = calculate(rows)
        second = calculate(rows)
        self.assertEqual(first, second)
        self.assertEqual(first.counts, {"CASHIER-1": 2})
        self.assertEqual(first.amounts, {"CASHIER-1": Decimal("6.00")})

    def test_generated_inputs_reconcile_and_are_not_mutated(self) -> None:
        rng = random.Random(9167)
        rows = [
            donation(
                row_number=index + 2,
                cashier=f"C-{(index // 2) % 8:02d}",
                amount=Decimal(rng.randrange(1, 10000)) / 100,
                transaction_id=f"T-{index // 2:04d}" if index % 7 else None,
            )
            for index in range(500)
        ]
        original = tuple(rows)

        result = calculate(rows)

        self.assertEqual(tuple(rows), original)
        self.assertEqual(
            result.donation_lines,
            result.accepted_lines + result.rejected_lines,
        )
        self.assertEqual(sum(result.counts.values()), result.donations_counted)
        self.assertEqual(calculate(rows), result)
        self.assertEqual(result.rejected_lines, 0)


if __name__ == "__main__":
    unittest.main()
