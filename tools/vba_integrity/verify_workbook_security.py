#!/usr/bin/env python3
"""Check workbook packages for selected static risk indicators, not malware."""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[2]
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
CT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
EXTERNAL_FORMULA = re.compile(r"\[[^\]]+\]|[A-Za-z0-9_./\\ ]+\|")
SENSITIVE_MARKERS = {
    "email-like-value": re.compile(
        rb"(?<![A-Za-z0-9.+_-])[A-Za-z0-9.+_-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}(?![A-Za-z0-9.-])"
    ),
    "cloud-access-key": re.compile(rb"\bAKIA[A-Z0-9]{16}\b"),
    "private-key-header": re.compile(rb"-----BEGIN [A-Z ]*PRIVATE KEY-----"),
    "github-token": re.compile(
        rb"\b(?:gh[pousr]_[A-Za-z0-9_]{20,}|github_pat_[A-Za-z0-9_]{20,})\b"
    ),
}


def scan_workbook(workbook: Path) -> dict:
    findings: list[dict[str, str]] = []
    expected_vba = workbook.suffix.lower() == ".xlsm"

    def add(code: str, member: str, detail: str) -> None:
        findings.append({"code": code, "member": member, "detail": detail})

    try:
        with zipfile.ZipFile(workbook, "r") as archive:
            names = archive.namelist()
            if len(names) != len(set(names)):
                raise ValueError("Workbook contains duplicate ZIP member names.")
            corrupt = archive.testzip()
            if corrupt is not None:
                raise ValueError(f"Workbook ZIP integrity failed at {corrupt}.")

            for name in names:
                path = Path(name)
                if path.is_absolute() or ".." in path.parts or "\\" in name:
                    add(
                        "unsafe-package-path",
                        name,
                        "Package member path is not a safe OOXML path.",
                    )
                payload = archive.read(name)
                lowered = name.lower()
                if lowered.endswith((".xml", ".rels")):
                    for code, pattern in SENSITIVE_MARKERS.items():
                        if pattern.search(payload):
                            add(
                                code,
                                name,
                                "Potential sensitive marker found; matching content is redacted.",
                            )
                if any(
                    part in lowered
                    for part in (
                        "xl/embeddings/",
                        "xl/activex/",
                        "xl/macrosheets/",
                        "xl/dialogsheets/",
                    )
                ):
                    add(
                        "embedded-or-macro-object",
                        name,
                        "Unexpected embedded, ActiveX, or macro-sheet part.",
                    )
                if lowered.startswith("customxml/"):
                    add("custom-xml", name, "Custom XML requires explicit review.")
                if lowered.startswith("xl/connections") or lowered.startswith("xl/querytables/"):
                    add(
                        "external-data-connection",
                        name,
                        "External data connection requires explicit review.",
                    )

            vba_parts = [name for name in names if name.lower() == "xl/vbaproject.bin"]
            if expected_vba and len(vba_parts) != 1:
                add(
                    "vba-project-count",
                    "xl/vbaProject.bin",
                    "Macro-enabled workbook must contain exactly one VBA project.",
                )
            if not expected_vba and vba_parts:
                add(
                    "unexpected-vba-project",
                    vba_parts[0],
                    "Non-macro workbook contains a VBA project.",
                )

            content_types_name = "[Content_Types].xml"
            if content_types_name not in names:
                raise ValueError("Workbook is missing [Content_Types].xml.")
            content_types = ElementTree.fromstring(archive.read(content_types_name))
            for item in content_types.findall(f"{CT_NS}Override"):
                content_type = item.attrib.get("ContentType", "").lower()
                if "macrosheet" in content_type or "dialogsheets" in content_type:
                    add(
                        "macro-sheet-content-type",
                        item.attrib.get("PartName", content_types_name),
                        "Excel 4.0 macro/dialog sheet content type requires review.",
                    )

            for name in names:
                if name.endswith(".rels"):
                    relationships = ElementTree.fromstring(archive.read(name))
                    for relationship in relationships.findall(f"{REL_NS}Relationship"):
                        if relationship.attrib.get("TargetMode", "").lower() == "external":
                            add(
                                "external-relationship",
                                name,
                                "External relationship target requires explicit review.",
                            )

                if name.endswith(".xml") and name.startswith("xl/worksheets/"):
                    root = ElementTree.fromstring(archive.read(name))
                    for formula in root.iter(f"{MAIN_NS}f"):
                        expression = "".join(formula.itertext())
                        if "DDE" in expression.upper() or EXTERNAL_FORMULA.search(expression):
                            add(
                                "external-or-dde-formula",
                                name,
                                "Formula contains an external or DDE indicator.",
                            )

                if name.endswith(".xml") and name.startswith("xl/"):
                    root = ElementTree.fromstring(archive.read(name))
                    if name == "xl/workbook.xml":
                        for sheet in root.findall(f".//{MAIN_NS}sheet"):
                            state = sheet.attrib.get("state", "visible").lower()
                            if state != "visible":
                                add(
                                    "hidden-worksheet",
                                    name,
                                    f"Worksheet has non-visible state {state!r}.",
                                )
                        for defined_name in root.findall(f".//{MAIN_NS}definedName"):
                            expression = "".join(defined_name.itertext())
                            if "DDE" in expression.upper() or EXTERNAL_FORMULA.search(expression):
                                add(
                                    "external-or-dde-defined-name",
                                    name,
                                    "Defined name contains an external or DDE indicator.",
                                )
    except (OSError, zipfile.BadZipFile, ElementTree.ParseError, ValueError) as exc:
        return {
            "status": "FAIL",
            "workbook": str(workbook),
            "findings": findings,
            "error": str(exc),
            "scope": "Selected static indicators only; not a malware or complete security audit.",
        }

    return {
        "status": "FAIL" if findings else "PASS",
        "workbook": str(workbook),
        "findings": findings,
        "scope": "Selected static indicators only; not a malware or complete security audit.",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "workbooks",
        nargs="*",
        type=Path,
        default=[
            ROOT / "Foodbank_Donation_Counter.xlsm",
            ROOT / "En - Holiday Foodbank Campaign.xlsx",
        ],
    )
    args = parser.parse_args()
    reports = [scan_workbook(path.resolve()) for path in args.workbooks]
    status = "FAIL" if any(item["status"] == "FAIL" for item in reports) else "PASS"
    print(json.dumps({"status": status, "workbooks": reports}, indent=2))
    return int(status != "PASS")


if __name__ == "__main__":
    raise SystemExit(main())
