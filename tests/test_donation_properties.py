from __future__ import annotations

import random
import unittest
from decimal import Decimal

from donation_reference import DONATION_DESCRIPTION, ExcelError, SourceRow, calculate


def snapshot(result):
    return (
        result.counts,
        result.amounts,
        result.donations_counted,
        result.donation_lines,
        result.accepted_lines,
        result.rejected_lines,
        result.missing_cashier_lines,
        tuple(sorted(result.reviews, key=lambda review: review.row_number)),
    )


class DonationReferencePropertyTests(unittest.TestCase):
    def test_generated_inputs_are_order_independent_and_reconcile(self) -> None:
        rng = random.Random(20261207)
        cashiers = ("C-001", "C-002", "C-003", None, ExcelError("#N/A"))
        descriptions = (
            DONATION_DESCRIPTION,
            f"{DONATION_DESCRIPTION} $2.50",
            "Holiday Food Bank Donation Drive",
            "",
            ExcelError("#VALUE!"),
        )
        amounts = (
            Decimal("0.01"),
            Decimal("1.25"),
            Decimal("9.99"),
            Decimal("1.005"),
            Decimal("0"),
            ExcelError("#DIV/0!"),
        )
        transaction_ids = ("T-01", "T-02", "T-03", "", None)

        for case in range(64):
            rows = [
                SourceRow(
                    row_number=index + 2,
                    cashier=rng.choice(cashiers),
                    description=rng.choice(descriptions),
                    amount=rng.choice(amounts),
                    transaction_id=rng.choice(transaction_ids),
                    quantity=rng.randrange(1, 8),
                    additional_values=(rng.choice((None, "marker", ExcelError("#N/A"))),),
                )
                for index in range(48)
            ]
            original = tuple(rows)
            expected = calculate(rows)
            permuted = list(rows)
            rng.shuffle(permuted)
            actual = calculate(permuted)

            with self.subTest(case=case):
                self.assertEqual(snapshot(actual), snapshot(expected))
                self.assertEqual(tuple(rows), original)
                self.assertEqual(
                    expected.donation_lines,
                    expected.accepted_lines + expected.rejected_lines,
                )
                self.assertEqual(
                    sum(expected.counts.values()),
                    expected.donations_counted,
                )
                with_empty_rows = calculate(
                    [*rows, SourceRow(1000 + case, None, None, None, None, None)]
                )
                self.assertEqual(snapshot(with_empty_rows), snapshot(expected))


if __name__ == "__main__":
    unittest.main()
