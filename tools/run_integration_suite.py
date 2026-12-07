"""Agent-friendly entry point for the existing trusted Windows Excel test harness."""

from __future__ import annotations

import argparse
import json
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEVKIT_COMMIT = "0e2270108cc5e8e917d3d21bb7b602a3f9c78ff2"


def run(command: list[str], log: Path, timeout: int, *, unittest_suite: bool = False) -> None:
    with log.open("w", encoding="utf-8") as stream:
        result = subprocess.run(
            command, cwd=ROOT, stdout=stream, stderr=subprocess.STDOUT,
            timeout=timeout, check=False,
        )
    if result.returncode:
        raise RuntimeError(f"Command exited {result.returncode}; inspect {log.name}.")
    if unittest_suite:
        output = log.read_text(encoding="utf-8")
        count = re.search(r"^Ran (\d+) tests? in ", output, re.MULTILINE)
        if not count or int(count.group(1)) == 0:
            raise RuntimeError(f"Python test suite did not report any tests; inspect {log.name}.")
        if not re.search(r"^OK\s*$", output, re.MULTILINE):
            raise RuntimeError(f"Python test suite was skipped or incomplete; inspect {log.name}.")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--devkit-root", type=Path, required=True)
    parser.add_argument("--report-directory", type=Path, required=True)
    args = parser.parse_args()
    report_dir = args.report_directory.resolve()
    report_dir.mkdir(parents=True, exist_ok=False)
    report = {
        "status": "not_run",
        "started_utc": datetime.now(timezone.utc).isoformat(),
        "platform": platform.platform(),
        "scope": "disposable instrumented workbooks; not production compile or physical click",
        "steps": [],
        "skipped_tests": [],
    }
    exit_code = 1
    try:
        run(
            [sys.executable, "-m", "unittest", "discover", "-s", "tests", "-p", "test_*.py", "-v"],
            report_dir / "package-tests.log", 180, unittest_suite=True,
        )
        report["steps"].append({"name": "package_and_source_checks", "status": "passed"})
        if platform.system() != "Windows":
            report["skipped_tests"].append({
                "name": "desktop_excel",
                "reason": "This harness requires Windows desktop Excel; VBA was not executed.",
            })
        else:
            import psutil

            if any(process.info["name"] and process.info["name"].lower() == "excel.exe"
                   for process in psutil.process_iter(["name"])):
                raise RuntimeError("Excel is already running. Use a dedicated idle test account.")
            devkit = args.devkit_root.resolve(strict=True)
            commit = subprocess.run(
                ["git", "-C", str(devkit), "rev-parse", "HEAD"], capture_output=True,
                text=True, check=True, timeout=30,
            ).stdout.strip()
            dirty = subprocess.run(
                ["git", "-C", str(devkit), "status", "--porcelain", "--untracked-files=all"],
                capture_output=True, text=True, check=True, timeout=30,
            ).stdout.strip()
            if commit != DEVKIT_COMMIT or dirty:
                raise ValueError("Devkit must be a clean checkout of the pinned commit.")
            runner = devkit / "tools/vba/run_vba.py"
            if not runner.is_file():
                raise FileNotFoundError(runner)
            run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command",
                 "$ErrorActionPreference = 'Stop'; "
                 "$licenses = Get-CimInstance SoftwareLicensingProduct | "
                 "Where-Object { $_.Name -match 'Office|Microsoft 365' -and $_.LicenseStatus -eq 1 }; "
                 "if (-not $licenses) { throw 'No activated Office product detected.' }; "
                 "Write-Output 'Activated Office product detected.'"],
                report_dir / "office-license.log", 60,
            )
            # TemporaryDirectory removes only this invocation's synthetic workbook copies.
            with tempfile.TemporaryDirectory(prefix="foodbank-integration-") as temporary:
                directory = Path(temporary)
                for name in (
                    "En - Holiday Foodbank Campaign.xlsx",
                    "En - Holiday Foodbank Campaign(1).xlsx",
                    "En - Holiday Foodbank Campaign (12).xlsx",
                    "En - Holiday Foodbank Campaign (backup).xlsx",
                ):
                    shutil.copyfile(ROOT / "En - Holiday Foodbank Campaign.xlsx", directory / name)
                workbook = directory / "Foodbank_Donation_Counter-test.xlsm"
                shutil.copyfile(ROOT / "Foodbank_Donation_Counter.xlsm", workbook)
                run(
                    [sys.executable, "-m", "scripts.build_test_workbook", str(workbook)],
                    report_dir / "instrumentation.log", 120,
                )
                run(
                    [sys.executable, str(runner), "--workbook", str(workbook),
                     "--code", f"DonationCounterTests={ROOT / 'tests/vba/DonationCounterIntegration.bas'}",
                     "--run", "RunDonationCounterIntegrationTests",
                     "--expect", "cell:Dashboard!C14=PASS", "--cleanup", "--ascii",
                     "--budget", "1800", "--hard-budget", "1740",
                     "--report", str(report_dir / "excel-integration-report.json")],
                    report_dir / "excel-integration.log", 1860,
                )
                report["steps"].append({"name": "desktop_integration", "status": "passed"})
                run(
                    [sys.executable, str(ROOT / "tests/excel_oracle.py"),
                     "--directory", str(directory / "oracle-cases"),
                     "--instrumented-workbook", str(workbook),
                     "--devkit-runner", str(runner),
                     "--report", str(report_dir / "oracle-report.json"),
                     "--log", str(report_dir / "oracle.log")],
                    report_dir / "oracle-process.log", 1560,
                )
                report["steps"].append({"name": "oracle_comparison", "status": "passed"})
                report["status"] = "passed"
                exit_code = 0
    except Exception:
        report["status"] = "failed"
        report["error"] = traceback.format_exc()
    finally:
        if report["status"] == "failed":
            completed_steps = {step["name"] for step in report["steps"]}
            report["unverified_tests"] = [
                name for name in ("desktop_integration", "oracle_comparison")
                if name not in completed_steps
            ]
        report["finished_utc"] = datetime.now(timezone.utc).isoformat()
        (report_dir / "suite-report.json").write_text(
            json.dumps(report, indent=2) + "\n", encoding="utf-8",
        )
        print(json.dumps(report))
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
