from __future__ import annotations

import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path

from tools.vba_integrity.verify_workbook_security import scan_workbook


CONTENT_TYPES = """\
<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>
"""
WORKBOOK = """\
<?xml version="1.0" encoding="UTF-8"?>
<workbook
  xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>
"""
RELATIONSHIPS = """\
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
"""


def write_package(path: Path, *, extra: dict[str, str] | None = None) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", CONTENT_TYPES)
        archive.writestr("xl/workbook.xml", WORKBOOK)
        archive.writestr("xl/_rels/workbook.xml.rels", RELATIONSHIPS)
        for name, value in (extra or {}).items():
            archive.writestr(name, value)


class WorkbookSecurityTests(unittest.TestCase):
    def test_accepts_minimal_non_macro_ooxml_package(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "fixture.xlsx"
            write_package(workbook)
            report = scan_workbook(workbook)

        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["findings"], [])
        self.assertIn("not a malware", report["scope"])

    def test_detects_external_relationship_and_hidden_sheet(self) -> None:
        external_rels = """\
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="externalLink" Target="https://example.invalid/book.xlsx" TargetMode="External"/>
</Relationships>
"""
        workbook_xml = WORKBOOK.replace(
            'name="Data" sheetId="1"',
            'name="Data" sheetId="1" state="veryHidden"',
        )
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "fixture.xlsx"
            with zipfile.ZipFile(workbook, "w") as archive:
                archive.writestr("[Content_Types].xml", CONTENT_TYPES)
                archive.writestr("xl/workbook.xml", workbook_xml)
                archive.writestr("xl/_rels/workbook.xml.rels", external_rels)
            report = scan_workbook(workbook)

        codes = {finding["code"] for finding in report["findings"]}
        self.assertEqual(report["status"], "FAIL")
        self.assertIn("external-relationship", codes)
        self.assertIn("hidden-worksheet", codes)
        self.assertNotIn("https://example.invalid/book.xlsx", str(report))

    def test_detects_dde_formula_and_unexpected_vba_project(self) -> None:
        worksheet = """\
<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><f>cmd|' /C calc'!A0</f></c></row></sheetData>
</worksheet>
"""
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "fixture.xlsx"
            write_package(
                workbook,
                extra={
                    "xl/worksheets/sheet1.xml": worksheet,
                    "xl/vbaProject.bin": "unexpected",
                },
            )
            report = scan_workbook(workbook)

        codes = {finding["code"] for finding in report["findings"]}
        self.assertIn("unexpected-vba-project", codes)
        self.assertIn("external-or-dde-formula", codes)
        self.assertNotIn("calc", str(report))

    def test_scans_workbook_text_for_sensitive_markers_without_echoing_values(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "fixture.xlsx"
            write_package(
                workbook,
                extra={
                    "xl/sharedStrings.xml": (
                        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                        "<si><t>synthetic@example.invalid ghp_"
                        + "X" * 24
                        + "</t></si></sst>"
                    )
                },
            )
            report = scan_workbook(workbook)

        codes = {finding["code"] for finding in report["findings"]}
        self.assertIn("email-like-value", codes)
        self.assertIn("github-token", codes)
        self.assertTrue(
            all(
                "redacted" in finding["detail"]
                for finding in report["findings"]
                if finding["code"] in {"email-like-value", "github-token"}
            )
        )
        self.assertNotIn("synthetic@example.invalid", str(report))
        self.assertNotIn("ghp_", str(report))

    def test_detects_active_objects_macro_sheets_and_data_connections(self) -> None:
        macro_types = CONTENT_TYPES.replace(
            "</Types>",
            '<Override PartName="/xl/macrosheets/sheet1.xml" '
            'ContentType="application/vnd.ms-excel.macrosheet+xml"/></Types>',
        )
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "fixture.xlsx"
            with zipfile.ZipFile(workbook, "w") as archive:
                archive.writestr("[Content_Types].xml", macro_types)
                archive.writestr("xl/workbook.xml", WORKBOOK)
                archive.writestr("xl/_rels/workbook.xml.rels", RELATIONSHIPS)
                archive.writestr("xl/activeX/activeX1.bin", b"synthetic")
                archive.writestr("xl/connections.xml", "<connections/>")
                archive.writestr("customXml/item1.xml", "<root/>")
            report = scan_workbook(workbook)

        codes = {finding["code"] for finding in report["findings"]}
        self.assertIn("embedded-or-macro-object", codes)
        self.assertIn("macro-sheet-content-type", codes)
        self.assertIn("external-data-connection", codes)
        self.assertIn("custom-xml", codes)

    def test_macro_enabled_workbook_requires_one_project_part(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "fixture.xlsm"
            write_package(workbook)
            missing = scan_workbook(workbook)
            with zipfile.ZipFile(workbook, "a") as archive:
                archive.writestr("xl/vbaProject.bin", b"synthetic")
            present = scan_workbook(workbook)

        self.assertIn(
            "vba-project-count",
            {finding["code"] for finding in missing["findings"]},
        )
        self.assertEqual(present["status"], "PASS")

    def test_rejects_duplicate_members_and_corrupt_packages(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            duplicate = Path(directory) / "duplicate.xlsx"
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", UserWarning)
                with zipfile.ZipFile(duplicate, "w") as archive:
                    archive.writestr("same", "one")
                    archive.writestr("same", "two")
            duplicate_report = scan_workbook(duplicate)
            corrupt = Path(directory) / "corrupt.xlsx"
            corrupt.write_bytes(b"not an OOXML package")
            corrupt_report = scan_workbook(corrupt)

        self.assertEqual(duplicate_report["status"], "FAIL")
        self.assertIn("duplicate ZIP member", duplicate_report["error"])
        self.assertEqual(corrupt_report["status"], "FAIL")
        self.assertIn("File is not a zip file", corrupt_report["error"])


if __name__ == "__main__":
    unittest.main()
