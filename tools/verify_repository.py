#!/usr/bin/env python3
"""Unified repository verification entry point."""

from __future__ import annotations

import argparse
import hashlib
import json
import platform
import re
import subprocess
import sys
import time
import unittest
import zipfile
from datetime import datetime, timezone
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def run_tests() -> dict:
    log = Path("/tmp/temp-contest-unittest.log")
    result = subprocess.run(
        [sys.executable, "-m", "unittest", "discover", "-s", "tests", "-p", "test_*.py", "-v"],
        cwd=ROOT,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        check=False,
    )
    log.write_text(result.stdout, encoding="utf-8")
    match = re.search(r"Ran (\d+) tests?", result.stdout)
    run_count = int(match.group(1)) if match else 0
    failures = result.stdout.count("FAIL:")
    errors = result.stdout.count("ERROR:")
    return {
        "status": "PASS" if result.returncode == 0 else "FAIL",
        "run": run_count,
        "failures": failures,
        "errors": errors,
        "log": str(log),
    }


def verify_source() -> dict:
    result = subprocess.run(
        [sys.executable, "tools/vba_integrity/verify_source.py",
         "--workbook", str(ROOT / "Foodbank_Donation_Counter.xlsm"),
         "--source", str(ROOT / "Foodbank_Donation_Counter.bas")],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=False,
    )
    passed = result.returncode == 0
    message = (result.stdout or result.stderr).strip()
    return {"status": "PASS" if passed else "FAIL", "detail": message}


def verify_workbook() -> dict:
    try:
        with zipfile.ZipFile(ROOT / "Foodbank_Donation_Counter.xlsm") as archive:
            if archive.testzip() is not None:
                raise ValueError("XLSM ZIP integrity failed.")
        with zipfile.ZipFile(ROOT / "En - Holiday Foodbank Campaign.xlsx") as archive:
            if archive.testzip() is not None:
                raise ValueError("Campaign XLSX ZIP integrity failed.")
        return {"status": "PASS", "detail": "Both workbook ZIP packages are valid."}
    except Exception as exc:
        return {"status": "FAIL", "detail": str(exc)}


def verify_security() -> dict:
    suspicious = []
    for path in ROOT.rglob("*"):
        if not path.is_file() or ".git" in path.parts or path.suffix.lower() in {".xlsx", ".xlsm"}:
            continue
        if path == ROOT / "tools/verify_repository.py":
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except (UnicodeDecodeError, OSError):
            continue
        if re.search(r"AKIA[A-Z0-9]{16}", text) or "-----BEGIN PRIVATE KEY-----" in text:
            suspicious.append(str(path.relative_to(ROOT)))
    return {
        "status": "PASS" if not suspicious else "FAIL",
        "detail": "No obvious private-key or AWS access-key markers found." if not suspicious
        else "Suspicious secret markers found.",
        "files": suspicious,
    }


def verify_desktop() -> dict:
    if platform.system() != "Windows":
        return {
            "status": "NOT_VERIFIED",
            "detail": "Licensed Windows desktop Excel is unavailable in this Linux environment.",
        }
    return {
        "status": "NOT_VERIFIED",
        "detail": "Use tools/run_integration_suite.py on the dedicated Windows Excel runner.",
    }


def benchmark_reference() -> dict:
    sys.path.insert(0, str(ROOT / "tests"))
    from donation_reference import DONATION_DESCRIPTION, SourceRow, calculate
    timings = {}
    for size in (162, 5000, 10000, 25000, 50000, 100000):
        rows = [
            SourceRow(i + 2, f"C-{i % 250:03d}", DONATION_DESCRIPTION,
                      Decimal("1.25"), f"T-{i:06d}", i % 9)
            for i in range(size)
        ]
        samples = []
        for _ in range(3):
            start = time.perf_counter()
            result = calculate(rows)
            samples.append(time.perf_counter() - start)
            if result.donations_counted != size:
                raise AssertionError("Reference benchmark reconciliation failed.")
        timings[str(size)] = {
            "median_seconds": sorted(samples)[1],
            "worst_seconds": max(samples),
        }
    return {"status": "PASS", "measurements": timings}


def main() -> int:
    sys.path.insert(0, str(ROOT))
    sys.path.insert(0, str(ROOT / "tests"))
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--all", action="store_true")
    parser.add_argument("--static", action="store_true")
    parser.add_argument("--workbook", action="store_true")
    parser.add_argument("--vba", action="store_true")
    parser.add_argument("--oracle", action="store_true")
    parser.add_argument("--security", action="store_true")
    parser.add_argument("--desktop", action="store_true")
    parser.add_argument("--performance", action="store_true")
    parser.add_argument("--release", action="store_true")
    parser.add_argument("--json", type=Path)
    parser.add_argument("--markdown", type=Path)
    args = parser.parse_args()
    selected = args.all or args.static or args.workbook or args.vba or args.oracle or args.security or args.desktop or args.performance or args.release
    if not selected:
        args.all = True

    report = {
        "commit_sha": subprocess.run(
            ["git", "-C", str(ROOT), "rev-parse", "HEAD"],
            capture_output=True, text=True, check=True
        ).stdout.strip(),
        "started_utc": datetime.now(timezone.utc).isoformat(),
        "platform": platform.platform(),
        "python": platform.python_version(),
        "status": "PASS",
        "checks": {},
    }
    if args.all or args.static or args.oracle:
        report["checks"]["python_tests"] = run_tests()
    if args.all or args.workbook:
        report["checks"]["workbook_package"] = verify_workbook()
    if args.all or args.vba:
        report["checks"]["vba_source"] = verify_source()
    if args.all or args.security:
        report["checks"]["security_markers"] = verify_security()
    if args.all or args.performance:
        report["checks"]["python_performance"] = benchmark_reference()
    if args.all or args.desktop or args.release:
        report["checks"]["desktop_excel"] = verify_desktop()

    statuses = [item["status"] for item in report["checks"].values()]
    if "FAIL" in statuses:
        report["status"] = "FAIL"
        exit_code = 1
    elif "NOT_VERIFIED" in statuses or "SKIPPED" in statuses or "BLOCKED" in statuses:
        report["status"] = "NOT_VERIFIED"
        exit_code = 2
    else:
        exit_code = 0
    report["finished_utc"] = datetime.now(timezone.utc).isoformat()

    json_text = json.dumps(report, indent=2) + "\n"
    lines = [
        "# Repository Verification",
        "",
        f"- Commit: `{report['commit_sha']}`",
        f"- Status: **{report['status']}**",
        f"- Platform: `{report['platform']}`",
        f"- Python: `{report['python']}`",
        "",
    ]
    for name, check in report["checks"].items():
        detail = check.get("detail", "")
        lines.append(
            f"- **{name}: {check['status']}**"
            + (f" — {detail}" if detail else "")
        )

    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(json_text, encoding="utf-8")
    if args.markdown:
        args.markdown.parent.mkdir(parents=True, exist_ok=True)
        args.markdown.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(json_text, end="")
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
