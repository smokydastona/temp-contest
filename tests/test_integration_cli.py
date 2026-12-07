import importlib.util
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from unittest.mock import patch

spec = importlib.util.spec_from_file_location(
    "integration_cli", Path(__file__).resolve().parents[1] / "tools/run_integration_suite.py"
)
integration_cli = importlib.util.module_from_spec(spec)
spec.loader.exec_module(integration_cli)


class IntegrationCliTests(unittest.TestCase):
    def test_package_preflight_rejects_skipped_empty_and_incomplete_suites(self):
        cases = (
            ("Ran 2 tests in 0.001s\n\nOK\n", True),
            ("Ran 2 tests in 0.001s\n\nOK (skipped=1)\n", False),
            ("Ran 0 tests in 0.001s\n\nOK\n", False),
            ("test runner terminated early\n", False),
        )
        with tempfile.TemporaryDirectory() as temporary:
            log = Path(temporary) / "tests.log"
            for output, passes in cases:
                with self.subTest(output=output):
                    command = [sys.executable, "-c", f"print({output!r}, end='')"]
                    if passes:
                        integration_cli.run(command, log, 30, unittest_suite=True)
                    else:
                        with self.assertRaises(RuntimeError):
                            integration_cli.run(command, log, 30, unittest_suite=True)

    def test_non_windows_reports_not_run_without_invoking_excel(self):
        with tempfile.TemporaryDirectory() as temporary:
            directory = Path(temporary) / "report"
            args = ["runner", "--devkit-root", temporary, "--report-directory", str(directory)]
            with patch("sys.argv", args), patch.object(integration_cli, "run") as run, \
                    patch.object(integration_cli.platform, "system", return_value="Linux"), \
                    redirect_stdout(StringIO()) as output:
                self.assertEqual(integration_cli.main(), 1)
            report = json.loads(output.getvalue())
            self.assertEqual(report["status"], "not_run")
            self.assertEqual(report["skipped_tests"][0]["name"], "desktop_excel")
            self.assertEqual(run.call_count, 1)
            self.assertEqual(json.loads((directory / "suite-report.json").read_text()), report)

    def test_source_validation_failure_blocks_desktop_execution(self):
        with tempfile.TemporaryDirectory() as temporary:
            directory = Path(temporary) / "report"
            args = ["runner", "--devkit-root", temporary, "--report-directory", str(directory)]
            with patch("sys.argv", args), \
                    patch.object(integration_cli, "run", side_effect=RuntimeError("source mismatch")) as run, \
                    redirect_stdout(StringIO()) as output:
                self.assertEqual(integration_cli.main(), 1)
            report = json.loads(output.getvalue())
            self.assertEqual(report["status"], "failed")
            self.assertIn("source mismatch", report["error"])
            self.assertEqual(run.call_count, 1)


if __name__ == "__main__":
    unittest.main()
