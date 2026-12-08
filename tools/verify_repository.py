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
import tempfile
import time
import unittest
import zipfile
from datetime import datetime, timezone
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def artifact_provenance() -> dict:
    artifacts = {
        "Foodbank_Donation_Counter.xlsm": ROOT / "Foodbank_Donation_Counter.xlsm",
        "Foodbank_Donation_Counter.bas": ROOT / "Foodbank_Donation_Counter.bas",
        "En - Holiday Foodbank Campaign.xlsx": ROOT / "En - Holiday Foodbank Campaign.xlsx",
    }
    try:
        hashes = {name: sha256(path) for name, path in artifacts.items()}
        source_path = artifacts["Foodbank_Donation_Counter.bas"]
        workbook_path = artifacts["Foodbank_Donation_Counter.xlsm"]
        source = source_path.read_text(encoding="cp1252")

        def normalize(text: str) -> str:
            return text.replace("\r\n", "\n").replace("\r", "\n")

        from oletools.olevba import VBA_Parser

        parser = VBA_Parser(str(workbook_path), disable_pcode=True)
        try:
            modules = [
                normalize(code)
                for _, _, _, code in parser.extract_macros()
                if "UpdateCashierDonationCounts" in code
            ]
        finally:
            parser.close()
        if len(modules) != 1:
            raise ValueError("Expected exactly one embedded donation-counter module.")

        with zipfile.ZipFile(workbook_path, "r") as archive:
            project_hash = hashlib.sha256(archive.read("xl/vbaProject.bin")).hexdigest()
        normalized_source = normalize(source).encode("cp1252")
        normalized_embedded = modules[0].encode("cp1252")
        matches = normalized_source == normalized_embedded
        hashes.update({
            "authoritative_vba_normalized_sha256": hashlib.sha256(
                normalized_source
            ).hexdigest(),
            "embedded_vba_source_normalized_sha256": hashlib.sha256(
                normalized_embedded
            ).hexdigest(),
            "vba_project_sha256": project_hash,
        })
        return {
            "status": "PASS" if matches else "FAIL",
            "hashes": hashes,
            "pcode_verified": False,
            "detail": (
                "Tracked workbook/source and normalized embedded source hashes recorded."
                if matches else "Embedded VBA source differs from the authoritative source."
            ),
        }
    except (
        OSError,
        UnicodeError,
        zipfile.BadZipFile,
        ValueError,
        ImportError,
        RuntimeError,
    ) as exc:
        return {
            "status": "FAIL",
            "hashes": {},
            "pcode_verified": False,
            "detail": f"Artifact provenance could not be established: {exc}",
        }


def run_tests(log_dir: Path | None = None) -> dict:
    result = subprocess.run(
        [sys.executable, "-m", "unittest", "discover", "-s", "tests", "-p", "test_*.py", "-v"],
        cwd=ROOT,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        check=False,
    )
    with tempfile.NamedTemporaryFile(
        mode="w", encoding="utf-8", prefix="temp-contest-unittest-",
        suffix=".log", dir=log_dir, delete=False,
    ) as log_file:
        log_file.write(result.stdout)
        log = Path(log_file.name)
    match = re.search(r"Ran (\d+) tests?", result.stdout)
    run_count = int(match.group(1)) if match else 0
    skipped_match = re.search(r"skipped=(\d+)", result.stdout)
    skipped = int(skipped_match.group(1)) if skipped_match else 0
    failures = result.stdout.count("FAIL:")
    errors = result.stdout.count("ERROR:")
    if result.returncode != 0 or run_count == 0:
        status = "FAIL"
    elif skipped:
        status = "NOT_VERIFIED"
    else:
        status = "PASS"
    return {
        "status": status,
        "run": run_count,
        "failures": failures,
        "errors": errors,
        "skipped": skipped,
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
        for filename in ("Foodbank_Donation_Counter.xlsm", "En - Holiday Foodbank Campaign.xlsx"):
            with zipfile.ZipFile(ROOT / filename) as archive:
                names = archive.namelist()
                if len(names) != len(set(names)):
                    raise ValueError(f"{filename} contains duplicate ZIP member names.")
                if archive.testzip() is not None:
                    raise ValueError(f"{filename} ZIP integrity failed.")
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
        "detail": "No configured private-key or AWS access-key markers found." if not suspicious
        else "Configured secret markers found.",
        "scope": "Heuristic marker scan of readable, non-workbook files; not a complete secret scan.",
        "files": suspicious,
    }


def verify_workbook_security() -> dict:
    from tools.vba_integrity.verify_workbook_security import scan_workbook

    workbooks = (
        ROOT / "Foodbank_Donation_Counter.xlsm",
        ROOT / "En - Holiday Foodbank Campaign.xlsx",
    )
    reports = [scan_workbook(path) for path in workbooks]
    failed = any(report["status"] != "PASS" for report in reports)
    return {
        "status": "FAIL" if failed else "PASS",
        "scope": "Selected OOXML static indicators only; not a malware or complete security audit.",
        "workbooks": reports,
    }


def verify_desktop() -> dict:
    if platform.system() != "Windows":
        return {
            "status": "NOT_VERIFIED",
            "detail": "The desktop harness requires licensed Windows desktop Excel.",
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
    parser.add_argument("--unit", action="store_true", help="Run the Python unit-test suite.")
    parser.add_argument("--python-oracle", action="store_true",
                        help="Run Python tests, including the independent reference-model tests.")
    parser.add_argument("--oracle", action="store_true",
                        help="Legacy alias for --python-oracle; does not execute Excel.")
    parser.add_argument("--security", action="store_true")
    parser.add_argument("--desktop", action="store_true")
    parser.add_argument("--performance", action="store_true")
    parser.add_argument("--release", action="store_true")
    parser.add_argument("--libreoffice", action="store_true",
                        help="Check limited Calc compatibility on disposable synthetic workbooks.")
    parser.add_argument("--linux", action="store_true",
                        help="Run Linux checks and separately report unexecuted Excel-only gates.")
    parser.add_argument("--json", type=Path)
    parser.add_argument("--markdown", type=Path)
    parser.add_argument("--test-log-dir", type=Path,
                        help="Directory for the retained Python suite log.")
    args = parser.parse_args()
    if args.linux and (args.all or args.desktop or args.release):
        parser.error("--linux cannot be combined with --all, --desktop, or --release")
    selected = (args.all or args.static or args.workbook or args.vba or args.unit
                or args.python_oracle or args.oracle or args.security or args.desktop
                or args.performance or args.release or args.libreoffice or args.linux)
    if not selected:
        args.all = True

    report = {
        "commit_sha": subprocess.run(
            ["git", "-C", str(ROOT), "rev-parse", "HEAD"],
            capture_output=True, text=True, check=True
        ).stdout.strip(),
        "working_tree_dirty": bool(subprocess.run(
            ["git", "-C", str(ROOT), "status", "--porcelain"],
            capture_output=True, text=True, check=True
        ).stdout),
        "started_utc": datetime.now(timezone.utc).isoformat(),
        "platform": platform.platform(),
        "python": platform.python_version(),
        "scope": "Linux validation only; not a release approval" if args.linux else "Selected checks",
        "status": "PASS",
        "checks": {},
    }
    report["checks"]["artifact_provenance"] = artifact_provenance()
    if args.all or args.linux or args.static or args.unit or args.python_oracle or args.oracle:
        if args.test_log_dir:
            args.test_log_dir.mkdir(parents=True, exist_ok=True)
        report["checks"]["python_tests"] = run_tests(args.test_log_dir)
    if args.all or args.linux or args.workbook:
        report["checks"]["workbook_package"] = verify_workbook()
    if args.all or args.linux or args.vba:
        report["checks"]["vba_source"] = verify_source()
    if args.all or args.linux or args.security:
        report["checks"]["security_markers"] = verify_security()
        report["checks"]["workbook_security"] = verify_workbook_security()
    if args.all or args.linux or args.libreoffice:
        from tools.libreoffice_check import verify_libreoffice

        report["checks"]["libreoffice_compatibility"] = verify_libreoffice()
    if args.all or args.performance:
        report["checks"]["python_performance"] = benchmark_reference()
    if args.all or args.desktop or args.release:
        report["checks"]["desktop_excel"] = verify_desktop()
    if args.linux:
        report["excel_only"] = {
            "vba_compilation": "NOT_EXECUTED",
            "runtime_integration": "NOT_EXECUTED",
            "physical_button": "NOT_EXECUTED",
        }
        report["release_ready"] = False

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
        f"- Working tree dirty: `{report['working_tree_dirty']}`",
        f"- Scope: {report['scope']}",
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
        for artifact, digest in check.get("hashes", {}).items():
            lines.append(f"  - `{artifact}` SHA-256: `{digest}`")
    for name, status in report.get("excel_only", {}).items():
        lines.append(f"- **{name}: {status}** — Not included in Linux validation.")
    if args.linux:
        lines.append("- **Release ready: No** — Excel-only gates remain unverified.")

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
