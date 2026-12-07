import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import excel_oracle
from donation_reference import DONATION_DESCRIPTION
from excel_oracle import (
    create_fixture,
    expected_output,
    extract_output,
    fixtures,
    generated_fixture,
)


class ExcelOracleTests(unittest.TestCase):
    def test_generated_differential_fixture_is_deterministic_and_varied(self):
        first = generated_fixture()
        second = generated_fixture()

        self.assertEqual(first, second)
        self.assertEqual(len(first), 255)
        self.assertEqual(
            {
                row[3]
                for row in first
                if isinstance(row[3], str) and row[3].startswith("GENERATED-")
            },
            {
                f"GENERATED-{index:03d}"
                for index in range(150)
                if index % 10 not in (5, 6, 7)
            },
        )
        expected = expected_output(first)
        self.assertEqual(
            expected["lines"],
            sum(
                1
                for row in first
                if row[1] == DONATION_DESCRIPTION
                or (
                    isinstance(row[1], str)
                    and row[1].startswith(DONATION_DESCRIPTION + " $")
                )
            ),
        )

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.source = Path(self.temp.name) / "source.xlsx"
        self.output = Path(self.temp.name) / "output.xlsx"
        self.rows = fixtures()["single"]
        create_fixture(self.source, self.rows)
        wb = load_workbook(self.source)
        ws = wb["Cashier Donation Summary"]
        for column, value in enumerate(("Cashier ID", "Number of Donations", "Total Donations ($)"), 1):
            ws.cell(1, column).value = value
        ws["A2"], ws["B2"], ws["C2"] = "A", 1, 2.5
        ws["A3"], ws["B3"], ws["C3"] = "Grand Total", 1, 2.5
        ws["E3"], ws["E4"], ws["E5"], ws["E6"], ws["E7"], ws["E8"] = 1, 1, 1, 0, 0, 1
        ws["A9"] = "Records Requiring Review"
        ws["J1"], ws["J2"], ws["J3"], ws["J4"] = (
            "Foodbank Donation Counter Output", "3", "123", 7
        )
        wb.save(self.output)
        wb.close()

    def test_extracts_summary_for_comparison_with_oracle(self):
        self.assertEqual(extract_output(self.output, self.source), expected_output(self.rows))

    def test_detects_mismatched_amount_and_source_mutation(self):
        wb = load_workbook(self.output)
        wb["Cashier Donation Summary"]["C2"] = 3
        wb.save(self.output)
        self.assertNotEqual(extract_output(self.output, self.source), expected_output(self.rows))
        wb["Prioritization"]["A2"] = "changed"
        wb.save(self.output)
        wb.close()
        with self.assertRaisesRegex(AssertionError, "Source transaction values changed"):
            extract_output(self.output, self.source)

    def test_rejects_fractional_donation_count(self):
        wb = load_workbook(self.output)
        wb["Cashier Donation Summary"]["B2"] = 1.5
        wb.save(self.output)
        wb.close()
        with self.assertRaisesRegex(AssertionError, "Invalid cashier count"):
            extract_output(self.output, self.source)

    def test_compares_complete_review_records_and_reasons(self):
        rows = fixtures()["duplicates"]
        create_fixture(self.source, rows)
        wb = load_workbook(self.source)
        ws = wb["Cashier Donation Summary"]
        ws["A1"], ws["B1"], ws["C1"] = "Cashier ID", "Number of Donations", "Total Donations ($)"
        ws["A2"], ws["B2"], ws["C2"] = "A", 1, 1
        ws["A3"], ws["B3"], ws["C3"] = "Grand Total", 1, 1
        ws["E3"], ws["E4"], ws["E5"], ws["E6"], ws["E7"], ws["E8"] = 4, 1, 1, 3, 0, 1
        ws["A9"] = "Records Requiring Review"
        ws["J1"], ws["J2"], ws["J3"], ws["J4"] = (
            "Foodbank Donation Counter Output", "3", "123", 9
        )
        for row, source_row in enumerate((2, 3, 4), start=11):
            ws.cell(row, 1).value = "Prioritization"
            ws.cell(row, 2).value = source_row
            ws.cell(row, 3).value = "T1"
            ws.cell(row, 4).value = "A"
            ws.cell(row, 5).value = rows[source_row - 2][1]
            ws.cell(row, 6).value = (
                "Duplicate source rows share the transaction ID. "
                "Transaction has invalid donation lines or conflicting cashiers."
            )
        wb.save(self.output)
        wb.close()
        self.assertEqual(extract_output(self.output, self.source), expected_output(rows))
        wb = load_workbook(self.output)
        wb["Cashier Donation Summary"]["F11"] = "Incorrect reason"
        wb.save(self.output)
        wb.close()
        self.assertNotEqual(extract_output(self.output, self.source), expected_output(rows))

    def test_runner_failures_are_reported_for_every_case(self):
        root = Path(self.temp.name)
        workbook = root / "counter-test.xlsm"
        workbook.write_bytes(b"synthetic test file")
        report = root / "report.json"
        args = [
            "excel_oracle.py", "--directory", str(root / "cases"),
            "--instrumented-workbook", str(workbook), "--devkit-runner", "runner.py",
            "--report", str(report), "--log", str(root / "runner.log"),
        ]
        with patch("sys.argv", args), patch("excel_oracle.subprocess.run") as run:
            run.return_value.returncode = 1
            run.return_value.stdout = ""
            run.return_value.stderr = "simulated runner failure"
            self.assertEqual(excel_oracle.main(), 1)
        results = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(results["outcome"], "failed")
        self.assertEqual(len(results["cases"]), len(fixtures()))
        self.assertTrue(all(case["outcome"] == "failed" for case in results["cases"]))


if __name__ == "__main__":
    unittest.main()
