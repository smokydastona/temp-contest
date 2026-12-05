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


class WorkbookStructureTests(unittest.TestCase):
    def test_campaign_workbook_is_intact_and_keeps_original_sheets(self):
        with zipfile.ZipFile(CAMPAIGN_BOOK) as workbook:
            self.assertIsNone(workbook.testzip())
        self.assertEqual(
            sheet_names(CAMPAIGN_BOOK),
            ["Prioritization", "Cashier Donation Summary"],
        )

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


if __name__ == "__main__":
    unittest.main()
