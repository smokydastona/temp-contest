import contextlib
import io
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
from openpyxl import load_workbook
from scripts import build_test_workbook, generate_mock_campaign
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
    def test_test_workbook_suppresses_automated_status_dialogs(self):
        source = SOURCE.read_text(encoding="cp1252")
        hooks = build_test_workbook.HOOKS.read_text(encoding="cp1252")
        instrumented = build_test_workbook.instrument(source, hooks)
        self.assertEqual(
            instrumented.count(
                "If Not IsTestConfirmationRequested() And Not IsTestCancellationRequested() Then"
            ),
            6,
        )
        self.assertNotRegex(instrumented, r"_\s*\n\s*End If")
        with self.assertRaisesRegex(ValueError, "six standalone message boxes"):
            build_test_workbook.instrument(source.replace('    MsgBox "Error "', '    Debug.Print "Error "'), hooks)

    def test_test_instrumentation_is_absent_from_production_and_confined_to_copy(self):
        source = SOURCE.read_text(encoding="cp1252")
        for marker in ("MaybeFailAtTestPoint", "IsTestConfirmationRequested",
                       "IsTestCancellationRequested", "IsTestFailureRequested", "TEST_CONFIRM",
                       "FAIL_RESTORE"):
            self.assertNotIn(marker, source)
        hooks = build_test_workbook.HOOKS.read_text(encoding="cp1252")
        instrumented = build_test_workbook.instrument(source, hooks)
        with self.assertRaises(ValueError):
            build_test_workbook.instrument(source.replace("    hasBackup = True\n", ""), hooks)
        with tempfile.TemporaryDirectory() as directory:
            copy = Path(directory) / "Foodbank_Donation_Counter-test.xlsm"
            shutil.copyfile(MACRO_BOOK, copy)
            with patch.object(sys, "argv", ["build_test_workbook", str(copy)]):
                build_test_workbook.main()
            self.assertEqual(embedded_source(copy), normalized_source(instrumented))
            self.assertEqual(embedded_source(MACRO_BOOK), normalized_source(source))
        with patch.object(sys, "argv", ["build_test_workbook", str(MACRO_BOOK)]):
            with self.assertRaises(ValueError):
                build_test_workbook.main()

    def test_campaign_workbook_is_intact_and_keeps_original_sheets(self):
        with zipfile.ZipFile(CAMPAIGN_BOOK) as workbook:
            self.assertIsNone(workbook.testzip())
        self.assertEqual(
            sheet_names(CAMPAIGN_BOOK),
            ["Prioritization", "Cashier Donation Summary"],
        )
        self.assertEqual(worksheet_values(CAMPAIGN_BOOK, "Cashier Donation Summary"), [])

    def test_campaign_fixture_contains_only_labeled_mock_transactions(self):
        workbook = load_workbook(CAMPAIGN_BOOK, read_only=True, data_only=False)
        try:
            sheet = workbook["Prioritization"]
            rows = sheet.iter_rows(values_only=True)
            headers = next(rows)
            self.assertEqual(
                headers,
                ("Store", "Date", "Time ", "Cashier", "Reg #", "UPC",
                 "Item Description", "Items Quantity", "Subtotal of Transactions $",
                 "Applied Filters", "Transaction ID", "Data Classification"),
            )
            transaction_ids = set()
            cashiers = set()
            descriptions = set()
            row_count = 0
            for row in rows:
                row_count += 1
                store, _, _, cashier, _, upc, description, _, amount, filters, transaction_id, classification = row
                self.assertEqual(store, "MOCK STORE - TEST ONLY")
                self.assertEqual(filters, "MOCK DATA - TEST ONLY")
                self.assertEqual(classification, "MOCK DATA - TEST ONLY")
                self.assertRegex(cashier, r"^MOCK-CASHIER-\d{4}$")
                self.assertRegex(upc, r"^MOCK-UPC-\d{4}$")
                self.assertRegex(transaction_id, r"^MOCK-TXN-\d{6}$")
                self.assertGreater(amount, 0)
                cashiers.add(cashier)
                transaction_ids.add(transaction_id)
                descriptions.add(description)
            self.assertGreaterEqual(row_count, 5000)
            self.assertGreaterEqual(len(cashiers), 250)
            self.assertEqual(len(transaction_ids), row_count)
            self.assertIn("Holiday Food Bank Donation $0.25", descriptions)
            self.assertIn("Holiday Food Bank Donation $5", descriptions)
            self.assertEqual(workbook.properties.creator, "Foodbank Donation Counter")
            self.assertFalse(workbook._external_links)
        finally:
            workbook.close()

    def test_mock_generator_reproduces_fixture_and_refuses_overwrite(self):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / CAMPAIGN_BOOK.name
            with patch.object(generate_mock_campaign, "OUTPUT", output), \
                 patch.object(sys, "argv", ["generate_mock_campaign.py"]), \
                 contextlib.redirect_stdout(io.StringIO()):
                generate_mock_campaign.main()
                before = output.read_bytes()
                with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
                    generate_mock_campaign.main()
                self.assertEqual(output.read_bytes(), before)

            expected = load_workbook(CAMPAIGN_BOOK, read_only=True, data_only=False)
            actual = load_workbook(output, read_only=True, data_only=False)
            try:
                self.assertEqual(actual.sheetnames, expected.sheetnames)
                for sheet in expected.sheetnames:
                    self.assertEqual(
                        list(actual[sheet].values), list(expected[sheet].values)
                    )
            finally:
                actual.close()
                expected.close()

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

    def test_published_summary_includes_required_cashier_totals(self):
        source = SOURCE.read_text(encoding="cp1252")
        summary_writer = source.split("Private Sub WriteSummary", 1)[1].split(
            "End Sub", 1
        )[0]
        self.assertIn('"Cashier ID"', summary_writer)
        self.assertIn('"Number of Donations"', summary_writer)
        self.assertIn('"Total Donations ($)"', summary_writer)

        dashboard = "\n".join(worksheet_values(MACRO_BOOK, "Dashboard"))
        self.assertIn("donation counts and dollar totals", dashboard)
        self.assertIn("Subtotal of Transactions $", source)
        self.assertIn("duplicateTransactions", source)
        self.assertIn("BuildSourceRowSignature", source)
        self.assertIn("Duplicate source rows share the transaction ID.", source)

    def test_repository_documents_keep_the_three_field_output_contract(self):
        required_files = (
            ROOT / "README.md",
            ROOT / "docs" / "USER_GUIDE.md",
            ROOT / "docs" / "TECHNICAL_DESIGN.md",
            ROOT / "docs" / "TESTING.md",
            ROOT / "docs" / "RELEASE_CHECKLIST.md",
            ROOT / "CHANGELOG.md",
        )
        for path in required_files:
            text = path.read_text(encoding="utf-8")
            normalized = text.lower()
            self.assertIn("cashier", normalized)
            self.assertIn("donation", normalized)
            if path.name != "CHANGELOG.md":
                self.assertRegex(normalized, r"(dollar|currency|value)")
            self.assertNotRegex(
                normalized,
                r"(count-only|counts only|do not display.*dollar|donation-dollar totals excluded)",
            )

    def test_production_macro_has_no_source_save_or_shell_execution(self):
        source = SOURCE.read_text(encoding="cp1252")
        self.assertNotRegex(
            source,
            r"(?im)^\s*(?:sourceBook|match)\.(?:Save|SaveAs|Close)\b",
        )
        self.assertNotRegex(source, r"(?i)\bApplication\s*\.\s*Run\b")
        self.assertNotRegex(
            source,
            r'(?im)^\s*(?:Shell\b|CreateObject\s*\(\s*"WScript\.Shell")',
        )


if __name__ == "__main__":
    unittest.main()
