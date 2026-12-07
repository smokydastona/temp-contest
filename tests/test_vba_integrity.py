from __future__ import annotations

import importlib
import shutil
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path

from tools.vba_integrity.verify_package import manifest
from tools.vba_integrity.verify_project import inspect_project
from tools.vba_integrity.verify_source import verify


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Foodbank_Donation_Counter.xlsm"
SOURCE = ROOT / "Foodbank_Donation_Counter.bas"


class VbaIntegrityTests(unittest.TestCase):
    def test_authoritative_source_and_embedded_source_match(self) -> None:
        passed, message = verify(WORKBOOK, SOURCE)
        self.assertTrue(passed, message)

    def test_project_package_contains_vba_project_and_hash(self) -> None:
        result = inspect_project(WORKBOOK)
        self.assertEqual(result["status"], "PASS")
        self.assertRegex(result["vba_project_sha256"], r"^[0-9a-f]{64}$")
        self.assertFalse(result["pcode_verified"])

    def test_package_manifest_is_complete_and_valid(self) -> None:
        package = manifest(WORKBOOK)
        self.assertIn("xl/vbaProject.bin", package)
        self.assertGreaterEqual(len(package), 10)
        with zipfile.ZipFile(WORKBOOK) as archive:
            self.assertIsNone(archive.testzip())

    def test_synchronizer_rejects_malformed_source_without_replacing_workbook(self) -> None:
        from scripts.sync_embedded_vba import synchronize

        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "counter.xlsm"
            source = Path(directory) / "counter.bas"
            shutil.copyfile(WORKBOOK, workbook)
            before = workbook.read_bytes()
            source.write_bytes(b"\x81")
            with self.assertRaises((UnicodeDecodeError, UnicodeEncodeError)):
                synchronize(workbook, source)
            self.assertEqual(workbook.read_bytes(), before)

    def test_synchronizer_rejects_duplicate_members_without_replacing_workbook(self) -> None:
        from scripts.sync_embedded_vba import synchronize

        for member in ("xl/vbaProject.bin", "[Content_Types].xml"):
            with self.subTest(member=member), tempfile.TemporaryDirectory() as directory:
                workbook = Path(directory) / "counter.xlsm"
                shutil.copyfile(WORKBOOK, workbook)
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore", UserWarning)
                    with zipfile.ZipFile(workbook, "a") as archive:
                        archive.writestr(member, b"duplicate")
                before = workbook.read_bytes()
                with self.assertRaisesRegex(ValueError, "duplicate ZIP member"):
                    synchronize(workbook, SOURCE)
                self.assertEqual(workbook.read_bytes(), before)
                with self.assertRaisesRegex(ValueError, "duplicate ZIP member"):
                    manifest(workbook)

    def test_repeated_synchronization_preserves_unrelated_package_members(self) -> None:
        from scripts.sync_embedded_vba import synchronize

        with tempfile.TemporaryDirectory() as directory:
            workbook = Path(directory) / "counter.xlsm"
            shutil.copyfile(WORKBOOK, workbook)
            before = manifest(workbook)
            for _ in range(2):
                synchronize(workbook, SOURCE)
                after = manifest(workbook)
                self.assertEqual(
                    {name: value for name, value in before.items() if name != "xl/vbaProject.bin"},
                    {name: value for name, value in after.items() if name != "xl/vbaProject.bin"},
                )
                passed, message = verify(workbook, SOURCE)
                self.assertTrue(passed, message)


if __name__ == "__main__":
    unittest.main()
