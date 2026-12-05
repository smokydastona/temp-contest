import re
import random
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree

from oletools.olevba import VBA_Parser
from scripts.sync_embedded_vba import VBA_PART, _find_module, synchronize

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "Foodbank_Donation_Counter.bas"
MACRO_BOOK = ROOT / "Foodbank_Donation_Counter.xlsm"
CAMPAIGN_BOOK = ROOT / "En - Holiday Foodbank Campaign.xlsx"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
VML_NS = "urn:schemas-microsoft-com:vml"
EXCEL_NS = "urn:schemas-microsoft-com:office:excel"


def normalized_source(value: str) -> str:
    return value.replace("\r\n", "\n").replace("\r", "\n")


def embedded_source(path: Path) -> str:
    parser = VBA_Parser(str(path), disable_pcode=True)
    try:
        modules = [
            code
            for _, _, _, code in parser.extract_macros()
            if "UpdateCashierDonationCounts" in code
        ]
    finally:
        parser.close()
    if len(modules) != 1:
        raise ValueError("Expected exactly one embedded donation-counter module.")
    return normalized_source(modules[0])


def sheet_names(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as workbook:
        root = ElementTree.fromstring(workbook.read("xl/workbook.xml"))
    return [
        sheet.attrib["name"]
        for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")
    ]


def worksheet_values(path: Path, sheet_name: str) -> list[str]:
    with zipfile.ZipFile(path) as workbook:
        workbook_root = ElementTree.fromstring(workbook.read("xl/workbook.xml"))
        relationships = ElementTree.fromstring(
            workbook.read("xl/_rels/workbook.xml.rels")
        )
        relationship_targets = {
            item.attrib["Id"]: item.attrib["Target"]
            for item in relationships.findall(
                f"{{http://schemas.openxmlformats.org/package/2006/relationships}}Relationship"
            )
        }
        shared_strings = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            strings_root = ElementTree.fromstring(workbook.read("xl/sharedStrings.xml"))
            shared_strings = [
                "".join(node.text or "" for node in item.findall(f".//{{{MAIN_NS}}}t"))
                for item in strings_root.findall(f"{{{MAIN_NS}}}si")
            ]
        sheet = next(
            item
            for item in workbook_root.findall(f".//{{{MAIN_NS}}}sheet")
            if item.attrib["name"] == sheet_name
        )
        target = relationship_targets[sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]]
        sheet_path = target.lstrip("/")
        if not sheet_path.startswith("xl/"):
            sheet_path = f"xl/{sheet_path}"
        sheet_root = ElementTree.fromstring(workbook.read(sheet_path))

    values = []
    for cell in sheet_root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row/{{{MAIN_NS}}}c"):
        value = cell.find(f"{{{MAIN_NS}}}v")
        if cell.attrib.get("t") == "s" and value is not None:
            values.append(shared_strings[int(value.text)])
        elif cell.attrib.get("t") == "inlineStr":
            values.append(
                "".join(node.text or "" for node in cell.findall(f".//{{{MAIN_NS}}}t"))
            )
        elif value is not None:
            values.append(value.text or "")
    return values


class WorkbookStructureTests(unittest.TestCase):
    def test_campaign_workbook_is_intact_and_keeps_original_sheets(self):
        with zipfile.ZipFile(CAMPAIGN_BOOK) as workbook:
            self.assertIsNone(workbook.testzip())
        self.assertEqual(
            sheet_names(CAMPAIGN_BOOK),
            ["Prioritization", "Cashier Donation Summary"],
        )
        self.assertEqual(worksheet_values(CAMPAIGN_BOOK, "Cashier Donation Summary"), [])

    def test_macro_workbook_contains_one_assigned_update_button(self):
        with zipfile.ZipFile(MACRO_BOOK) as workbook:
            self.assertIsNone(workbook.testzip())
            self.assertIn("xl/vbaProject.bin", workbook.namelist())
            drawing = ElementTree.fromstring(
                workbook.read("xl/drawings/vmlDrawing1.vml")
            )

        buttons = [
            shape
            for shape in drawing.findall(f".//{{{VML_NS}}}shape")
            if shape.find(f".//{{{EXCEL_NS}}}ClientData") is not None
            and shape.find(f".//{{{EXCEL_NS}}}ClientData").attrib.get("ObjectType")
            == "Button"
        ]
        self.assertEqual(len(buttons), 1)
        button = buttons[0]
        caption = "".join(button.find(f".//{{{VML_NS}}}textbox").itertext()).strip()
        action = button.find(f".//{{{EXCEL_NS}}}FmlaMacro").text
        self.assertEqual(caption, "UPDATE DONATION COUNTS")
        self.assertIn("UpdateCashierDonationCounts", action)
        self.assertEqual(sheet_names(MACRO_BOOK), ["Dashboard"])

    def test_embedded_module_matches_authoritative_vba_source(self):
        expected = normalized_source(SOURCE.read_text(encoding="cp1252"))
        embedded = embedded_source(MACRO_BOOK)
        self.assertEqual(embedded, expected)
        self.assertEqual(
            len(re.findall(r"(?im)^\s*Public Sub UpdateCashierDonationCounts\b", embedded)),
            1,
        )

    def test_source_check_rejects_trailing_whitespace_drift(self):
        with tempfile.TemporaryDirectory() as directory:
            altered = Path(directory) / "counter.bas"
            altered.write_text(SOURCE.read_text(encoding="cp1252") + " ", encoding="cp1252")
            with patch.object(sys.modules[__name__], "SOURCE", altered):
                with self.assertRaises(AssertionError):
                    self.test_embedded_module_matches_authoritative_vba_source()

    def test_synchronizer_grows_and_shrinks_without_padding_or_drift(self):
        source = normalized_source(SOURCE.read_text(encoding="cp1252"))
        rng = random.Random(42)
        comment = "".join(rng.choices("abcdefghijklmnopqrstuvwxyz0123456789", k=12000))
        expanded_source = source + "' " + comment + "\n"
        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "counter.xlsm"
            source_path = Path(directory) / "counter.bas"
            shutil.copyfile(MACRO_BOOK, workbook)
            with zipfile.ZipFile(workbook) as archive:
                original_parts = {
                    name: archive.read(name) for name in archive.namelist() if name != VBA_PART
                }

            source_path.write_text(expanded_source, encoding="cp1252")
            self.assertNotEqual(embedded_source(workbook), expanded_source)
            synchronize(workbook, source_path)
            self.assertEqual(embedded_source(workbook), expanded_source)
            with zipfile.ZipFile(workbook) as archive:
                expanded_project = archive.read(VBA_PART)
            _, expanded_size = _find_module(expanded_project)

            source_path.write_text(source, encoding="cp1252")
            synchronize(workbook, source_path)
            self.assertEqual(embedded_source(workbook), source)
            with zipfile.ZipFile(workbook) as archive:
                _, shrunk_size = _find_module(archive.read(VBA_PART))
                self.assertEqual(
                    {name: archive.read(name) for name in archive.namelist() if name != VBA_PART},
                    original_parts,
                )
            self.assertLess(shrunk_size, expanded_size)

            source_path.write_text(expanded_source, encoding="cp1252")
            synchronize(workbook, source_path)
            self.assertEqual(embedded_source(workbook), expanded_source)
            with zipfile.ZipFile(workbook) as archive:
                self.assertEqual(len(archive.read(VBA_PART)), len(expanded_project))

    def test_published_summary_contract_is_count_only(self):
        source = SOURCE.read_text(encoding="cp1252")
        summary_writer = source.split("Private Sub WriteSummary", 1)[1].split(
            "End Sub", 1
        )[0]
        self.assertIn('"Cashier ID"', summary_writer)
        self.assertIn('"Number of Donations"', summary_writer)
        self.assertNotRegex(
            summary_writer,
            re.compile(r"(?i)(donation dollars|total donations\s*\(\$\)|amount|subtotal)"),
        )

        dashboard = "\n".join(worksheet_values(MACRO_BOOK, "Dashboard"))
        self.assertIn("Counts each qualifying donation transaction once", dashboard)
        self.assertNotRegex(
            dashboard,
            re.compile(r"(?i)(donation dollars|dollar total|campaign dollars|financial ranking)"),
        )
        self.assertIn("Subtotal of Transactions $", source)


if __name__ == "__main__":
    unittest.main()
