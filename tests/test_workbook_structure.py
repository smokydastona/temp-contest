import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from oletools.olevba import VBA_Parser

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "Foodbank_Donation_Counter.bas"
MACRO_BOOK = ROOT / "Foodbank_Donation_Counter.xlsm"
CAMPAIGN_BOOK = ROOT / "En - Holiday Foodbank Campaign.xlsx"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
VML_NS = "urn:schemas-microsoft-com:vml"
EXCEL_NS = "urn:schemas-microsoft-com:office:excel"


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
        source = SOURCE.read_text(encoding="cp1252")
        parser = VBA_Parser(str(MACRO_BOOK), disable_pcode=True)
        try:
            modules = [
                code
                for _, _, filename, code in parser.extract_macros()
                if "UpdateCashierDonationCounts" in code
            ]
        finally:
            parser.close()

        self.assertEqual(len(modules), 1)
        embedded = modules[0].replace("\r\n", "\n").replace("\r", "\n").strip()
        expected = source.replace("\r\n", "\n").replace("\r", "\n").strip()
        self.assertEqual(embedded, expected)
        self.assertEqual(
            len(re.findall(r"(?im)^\s*Public Sub UpdateCashierDonationCounts\b", embedded)),
            1,
        )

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
        self.assertIn("Counts each exact donation transaction once", dashboard)
        self.assertNotRegex(
            dashboard,
            re.compile(r"(?i)(donation dollars|dollar total|campaign dollars|financial ranking)"),
        )
        self.assertIn("Subtotal of Transactions $", source)


if __name__ == "__main__":
    unittest.main()
