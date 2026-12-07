#!/usr/bin/env python3
"""Report the VBA project package hash and source boundary limitation."""

from __future__ import annotations

import argparse
import hashlib
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
VBA_PART = "xl/vbaProject.bin"


def inspect_project(workbook: Path) -> dict:
    with zipfile.ZipFile(workbook, "r") as archive:
        if archive.testzip() is not None:
            raise ValueError("Workbook ZIP integrity check failed.")
        if VBA_PART not in archive.namelist():
            raise ValueError("Workbook does not contain xl/vbaProject.bin.")
        payload = archive.read(VBA_PART)
    return {
        "status": "PASS",
        "vba_project_sha256": hashlib.sha256(payload).hexdigest(),
        "pcode_verified": False,
        "limitation": "Source/project-package checks do not prove P-code compilation or VBA execution.",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=ROOT / "Foodbank_Donation_Counter.xlsm")
    args = parser.parse_args()
    try:
        print(inspect_project(args.workbook.resolve()))
        return 0
    except Exception as exc:
        print(exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
