"""Exercise limited Calc compatibility using disposable, macro-free workbooks."""

from __future__ import annotations

import hashlib
import itertools
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from openpyxl import Workbook, load_workbook

from tools.vba_integrity.verify_workbook_security import scan_workbook


ROOT = Path(__file__).resolve().parents[1]
CAMPAIGN = ROOT / "En - Holiday Foodbank Campaign.xlsx"
CONTROL = ROOT / "Foodbank_Donation_Counter.xlsm"


def _project_hash() -> str:
    with zipfile.ZipFile(CONTROL) as archive:
        return hashlib.sha256(archive.read("xl/vbaProject.bin")).hexdigest()


def verify_libreoffice() -> dict:
    executable = shutil.which("libreoffice") or shutil.which("soffice")
    if executable is None:
        return {
            "status": "NOT_VERIFIED",
            "detail": "LibreOffice Calc is not installed; no compatibility check was run.",
        }

    try:
        campaign_hash = hashlib.sha256(CAMPAIGN.read_bytes()).hexdigest()
        control_hash = hashlib.sha256(CONTROL.read_bytes()).hexdigest()
        project_hash = _project_hash()
        with tempfile.TemporaryDirectory(prefix="foodbank-calc-") as directory:
            root = Path(directory)
            inputs = root / "input"
            outputs = root / "output"
            inputs.mkdir()
            outputs.mkdir()
            campaign_copy = inputs / "campaign.xlsx"
            shutil.copyfile(CAMPAIGN, campaign_copy)
            if scan_workbook(campaign_copy)["status"] != "PASS":
                return {
                    "status": "FAIL",
                    "detail": "The campaign copy failed the static risk-indicator scan.",
                }

            synthetic = inputs / "formula.xlsx"
            book = Workbook()
            sheet = book.active
            sheet["A1"], sheet["A2"], sheet["A3"] = 2, 3, "=SUM(A1:A2)"
            book.save(synthetic)
            book.close()

            result = subprocess.run(
                [
                    executable,
                    f"-env:UserInstallation={(root / 'profile').as_uri()}",
                    "--headless", "--norestore", "--nodefault", "--nofirststartwizard",
                    "--convert-to", "xlsx", "--outdir", str(outputs),
                    str(synthetic), str(campaign_copy),
                ],
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            )
            if result.returncode:
                return {
                    "status": "FAIL",
                    "detail": f"LibreOffice conversion failed (exit {result.returncode}): "
                    f"{(result.stderr or result.stdout).strip()[:1000]}",
                }
            formula_output = outputs / synthetic.name
            campaign_output = outputs / campaign_copy.name
            if not formula_output.is_file() or not campaign_output.is_file():
                return {"status": "FAIL", "detail": "LibreOffice did not produce both output files."}

            calculated = load_workbook(formula_output, read_only=True, data_only=True)
            formulas = load_workbook(formula_output, read_only=True, data_only=False)
            try:
                if calculated.active["A3"].value != 5 or formulas.active["A3"].value != "=SUM(A1:A2)":
                    return {"status": "FAIL", "detail": "Synthetic formula or its calculated value changed."}
            finally:
                calculated.close()
                formulas.close()

            before = load_workbook(campaign_copy, read_only=True, data_only=False)
            after = load_workbook(campaign_output, read_only=True, data_only=False)
            try:
                if before.sheetnames != after.sheetnames:
                    return {"status": "FAIL", "detail": "Campaign-copy worksheet names changed."}
                for name in before.sheetnames:
                    left = before[name].iter_rows(values_only=True)
                    right = after[name].iter_rows(values_only=True)
                    if any(a != b for a, b in itertools.zip_longest(left, right)):
                        return {
                            "status": "FAIL",
                            "detail": f"Campaign-copy cell values changed in worksheet {name!r}.",
                        }
            finally:
                before.close()
                after.close()
        version = subprocess.run(
            [executable, "--version"], capture_output=True, text=True, timeout=10, check=False
        )
        if version.returncode or not version.stdout.strip():
            return {"status": "FAIL", "detail": "Could not determine the LibreOffice version."}
        if hashlib.sha256(CAMPAIGN.read_bytes()).hexdigest() != campaign_hash:
            return {"status": "FAIL", "detail": "The original campaign workbook changed during validation."}
        if hashlib.sha256(CONTROL.read_bytes()).hexdigest() != control_hash:
            return {"status": "FAIL", "detail": "The original control workbook changed during validation."}
        if _project_hash() != project_hash:
            return {"status": "FAIL", "detail": "The original VBA project changed during validation."}
    except (
        OSError, ValueError, KeyError, EOFError, zipfile.BadZipFile,
        ElementTree.ParseError, subprocess.TimeoutExpired,
    ) as exc:
        return {"status": "FAIL", "detail": f"LibreOffice compatibility check failed: {exc}"}

    return {
        "status": "PASS",
        "version": version.stdout.strip(),
        "campaign_sha256_before": campaign_hash,
        "campaign_sha256_after": campaign_hash,
        "control_xlsm_sha256_before": control_hash,
        "control_xlsm_sha256_after": control_hash,
        "vba_project_sha256_before": project_hash,
        "vba_project_sha256_after": project_hash,
        "detail": (
            "Calc recalculated a synthetic formula and preserved cell values in a disposable "
            "synthetic campaign copy; VBA and Excel compatibility were not tested."
        ),
    }
