#!/usr/bin/env python3
"""Verify workbook ZIP integrity and produce an uncompressed member manifest."""

from __future__ import annotations

import argparse
import hashlib
import json
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


def manifest(workbook: Path) -> dict[str, dict]:
    with zipfile.ZipFile(workbook, "r") as archive:
        names = archive.namelist()
        if len(names) != len(set(names)):
            raise ValueError("Workbook contains duplicate ZIP member names.")
        if archive.testzip() is not None:
            raise ValueError("Workbook ZIP integrity check failed.")
        result = {}
        for name in names:
            info = archive.getinfo(name)
            payload = archive.read(info)
            result[name] = {
                "sha256": hashlib.sha256(payload).hexdigest(),
                "size": info.file_size,
                "compressed_size": info.compress_size,
                "compression_method": info.compress_type,
                "crc32": info.CRC,
                "date_time": list(info.date_time),
                "create_system": info.create_system,
                "external_attributes": info.external_attr,
                "internal_attributes": info.internal_attr,
                "flags": info.flag_bits,
            }
        return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=ROOT / "Foodbank_Donation_Counter.xlsm")
    parser.add_argument("--manifest", type=Path)
    args = parser.parse_args()
    try:
        result = manifest(args.workbook.resolve())
        output = json.dumps(result, indent=2, sort_keys=True)
        if args.manifest:
            args.manifest.parent.mkdir(parents=True, exist_ok=True)
            args.manifest.write_text(output + "\n", encoding="utf-8")
        else:
            print(output)
        return 0
    except Exception as exc:
        print(exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
