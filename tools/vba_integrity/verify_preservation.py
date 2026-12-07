#!/usr/bin/env python3
"""Compare uncompressed ZIP member manifests, allowing only VBA project change."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from verify_package import manifest

VBA_PART = "xl/vbaProject.bin"


def compare(before: dict, after: dict) -> list[str]:
    errors: list[str] = []
    if before.keys() != after.keys():
        errors.append("ZIP member names changed.")
    for name in sorted(set(before) & set(after)):
        if name != VBA_PART and before[name] != after[name]:
            errors.append(f"Unrelated ZIP member changed: {name}")
    if VBA_PART not in before or VBA_PART not in after:
        errors.append("VBA project member is missing.")
    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--before", type=Path, required=True)
    parser.add_argument("--after", type=Path, required=True)
    args = parser.parse_args()
    before = manifest(args.before.resolve())
    after = manifest(args.after.resolve())
    errors = compare(before, after)
    print(json.dumps({"status": "PASS" if not errors else "FAIL", "errors": errors}, indent=2))
    return 0 if not errors else 1


if __name__ == "__main__":
    raise SystemExit(main())
