from __future__ import annotations

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path
from unittest.mock import patch

from tools.libreoffice_check import verify_libreoffice
from tools.verify_repository import artifact_provenance, main, run_tests, verify_workbook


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

    def test_libreoffice_missing_is_not_verified(self) -> None:
        with patch("tools.libreoffice_check.shutil.which", return_value=None):
            self.assertEqual(verify_libreoffice()["status"], "NOT_VERIFIED")

    def test_libreoffice_timeout_and_missing_output_fail(self) -> None:
        with patch("tools.libreoffice_check.shutil.which", return_value="/test/soffice"):
            for result in (
                subprocess.TimeoutExpired("soffice", 120),
                subprocess.CompletedProcess([], 0, stdout="", stderr=""),
                subprocess.CompletedProcess([], 1, stdout="", stderr="conversion failed"),
            ):
                with self.subTest(result=result), patch(
                    "tools.libreoffice_check.subprocess.run",
                    side_effect=result if isinstance(result, Exception) else None,
                    return_value=result,
                ):
                    self.assertEqual(verify_libreoffice()["status"], "FAIL")

    def test_libreoffice_rejects_unscanned_input_before_launch(self) -> None:
        with patch("tools.libreoffice_check.shutil.which", return_value="/test/soffice"), \
             patch("tools.libreoffice_check.scan_workbook", return_value={"status": "FAIL"}), \
             patch("tools.libreoffice_check.subprocess.run") as run:
            self.assertEqual(verify_libreoffice()["status"], "FAIL")
            run.assert_not_called()

    def test_libreoffice_rejects_corrupt_converted_output(self) -> None:
        def fake_conversion(command, **kwargs):
            output = Path(command[command.index("--outdir") + 1])
            (output / "formula.xlsx").write_bytes(b"not a workbook")
            (output / "campaign.xlsx").write_bytes(b"not a workbook")
            return subprocess.CompletedProcess(command, 0, stdout="", stderr="")

        with patch("tools.libreoffice_check.shutil.which", return_value="/test/soffice"), \
             patch("tools.libreoffice_check.subprocess.run", side_effect=fake_conversion):
            self.assertEqual(verify_libreoffice()["status"], "FAIL")

    def test_linux_report_separates_excel_gates_from_linux_result(self) -> None:
        with patch.object(sys, "argv", ["verify_repository", "--linux"]), \
             patch("tools.verify_repository.artifact_provenance", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.run_tests", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_workbook", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_source", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_security", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_workbook_security", return_value={"status": "PASS"}), \
             patch("tools.libreoffice_check.verify_libreoffice", return_value={"status": "PASS"}), \
             contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(main(), 0)
        report = json.loads(output.getvalue())
        self.assertEqual(report["status"], "PASS")
        self.assertFalse(report["release_ready"])
        self.assertEqual(
            set(report["excel_only"].values()), {"NOT_EXECUTED"}
        )

    def test_linux_report_fails_closed_when_libreoffice_is_missing(self) -> None:
        with patch.object(sys, "argv", ["verify_repository", "--linux"]), \
             patch("tools.verify_repository.artifact_provenance", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.run_tests", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_workbook", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_source", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_security", return_value={"status": "PASS"}), \
             patch("tools.verify_repository.verify_workbook_security", return_value={"status": "PASS"}), \
             patch("tools.libreoffice_check.verify_libreoffice", return_value={"status": "NOT_VERIFIED"}), \
             contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(main(), 2)
        self.assertEqual(json.loads(output.getvalue())["status"], "NOT_VERIFIED")

    def test_linux_mode_cannot_weaken_release_mode(self) -> None:
        with patch.object(sys, "argv", ["verify_repository", "--linux", "--release"]), \
             contextlib.redirect_stderr(io.StringIO()), \
             self.assertRaises(SystemExit) as exc:
            main()
        self.assertEqual(exc.exception.code, 2)


if __name__ == "__main__":
    unittest.main()
