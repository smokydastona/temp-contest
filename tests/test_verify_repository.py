from __future__ import annotations

import subprocess
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path
from unittest.mock import patch

from tools.verify_repository import artifact_provenance, run_tests, verify_workbook


class VerifierTests(unittest.TestCase):
    def test_artifact_provenance_records_source_and_embedded_hashes(self) -> None:
        result = artifact_provenance()

        self.assertEqual(result["status"], "PASS", result["detail"])
        self.assertFalse(result["pcode_verified"])
        self.assertEqual(
            result["hashes"]["authoritative_vba_normalized_sha256"],
            result["hashes"]["embedded_vba_source_normalized_sha256"],
        )
        self.assertRegex(result["hashes"]["Foodbank_Donation_Counter.xlsm"], r"^[0-9a-f]{64}$")
        self.assertRegex(result["hashes"]["vba_project_sha256"], r"^[0-9a-f]{64}$")

    def test_test_results_do_not_report_skips_or_empty_runs_as_passes(self) -> None:
        cases = (
            ("Ran 2 tests in 0.001s\n\nOK\n", 0, "PASS", 2, 0),
            ("Ran 2 tests in 0.001s\n\nOK (skipped=1)\n", 0, "NOT_VERIFIED", 2, 1),
            ("Ran 0 tests in 0.001s\n\nOK\n", 0, "FAIL", 0, 0),
            ("test runner failed\n", 1, "FAIL", 0, 0),
        )
        with tempfile.TemporaryDirectory() as directory:
            for output, code, status, count, skipped in cases:
                with self.subTest(output=output), patch(
                    "tools.verify_repository.subprocess.run",
                    return_value=subprocess.CompletedProcess([], code, stdout=output),
                ):
                    result = run_tests(Path(directory))
                    self.assertEqual(result["status"], status)
                    self.assertEqual(result["run"], count)
                    self.assertEqual(result["skipped"], skipped)
                    self.assertEqual(Path(result["log"]).read_text(encoding="utf-8"), output)

    def test_workbook_check_rejects_duplicate_zip_members(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for name in ("Foodbank_Donation_Counter.xlsm", "En - Holiday Foodbank Campaign.xlsx"):
                with zipfile.ZipFile(root / name, "w") as archive:
                    archive.writestr("member", b"first")
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", UserWarning)
                with zipfile.ZipFile(root / "Foodbank_Donation_Counter.xlsm", "a") as archive:
                    archive.writestr("member", b"second")
            with patch("tools.verify_repository.ROOT", root):
                result = verify_workbook()
            self.assertEqual(result["status"], "FAIL")
            self.assertIn("duplicate ZIP member", result["detail"])


if __name__ == "__main__":
    unittest.main()
