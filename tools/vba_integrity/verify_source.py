#!/usr/bin/env python3
"""Verify that the standalone and embedded VBA source texts match."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


def normalize(source: str) -> str:
    return source.replace("\r\n", "\n").replace("\r", "\n")


def verify(workbook: Path, source: Path) -> tuple[bool, str]:
    try:
        from oletools.olevba import VBA_Parser

        expected = normalize(source.read_text(encoding="cp1252"))
        parser = VBA_Parser(str(workbook), disable_pcode=True)
        try:
            modules = [
                normalize(code)
                for _, _, _, code in parser.extract_macros()
                if "UpdateCashierDonationCounts" in code
            ]
        finally:
            parser.close()
        if len(modules) != 1:
            return False, "Expected exactly one embedded donation-counter module."
        if modules[0] != expected:
            return False, "Embedded VBA source differs from the authoritative .bas file."
        return True, "Standalone and embedded VBA source match."
    except Exception as exc:
        return False, f"VBA source verification failed: {exc}"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=ROOT / "Foodbank_Donation_Counter.xlsm")
    parser.add_argument("--source", type=Path, default=ROOT / "Foodbank_Donation_Counter.bas")
    args = parser.parse_args()
    passed, message = verify(args.workbook.resolve(), args.source.resolve())
    print(message)
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
