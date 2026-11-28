#!/usr/bin/env python3
'''Verify RaiseCode 2027 release ZIP, PDFs, XLSX formulas, CSV rows, and PNG dimensions.'''
import csv
import io
import zipfile
from pathlib import Path
from PIL import Image
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
ZIP_PATH = ROOT / "release" / "raisecode-2027-v1.0.zip"
COVER_PATH = ROOT / "images" / "cover-1280x720.png"
THUMB_PATH = ROOT / "images" / "thumbnail-600.png"

assert ZIP_PATH.exists() and ZIP_PATH.stat().st_size > 15000, "ZIP missing or too small"

with zipfile.ZipFile(ZIP_PATH, "r") as zf:
    names = set(zf.namelist())
    expected = {
        "RaiseCode_2027_Negotiation_Playbook.pdf",
        "RaiseCode_2027_QuickStart_CheatSheet.pdf",
        "RaiseCode_2027_Comp_Calculator.xlsx",
        "RaiseCode_2027_48_Scripts_Notion.csv",
    }
    assert expected.issubset(names), f"Missing files in ZIP: {expected - names}"

    # Verify PDFs start with %PDF and have substantial bytes
    for pdf_name in ("RaiseCode_2027_Negotiation_Playbook.pdf", "RaiseCode_2027_QuickStart_CheatSheet.pdf"):
        raw = zf.read(pdf_name)
        assert raw.startswith(b"%PDF"), f"{pdf_name} invalid PDF header"
        assert len(raw) > 3000, f"{pdf_name} unexpectedly small ({len(raw)} bytes)"

    # Verify CSV has 48 scripts + header = 49 rows, bilingual
    csv_text = zf.read("RaiseCode_2027_48_Scripts_Notion.csv").decode("utf-8-sig")
    rows = list(csv.reader(io.StringIO(csv_text)))
    assert len(rows) == 49, f"Expected 49 CSV rows (header+48), got {len(rows)}"
    assert all(len(r) == 9 and r[7].strip() and r[8].strip() for r in rows[1:]), "Empty EN/KO cells in CSV"

    # Verify XLSX has 4 sheets & >= 30 live formulas
    wb = load_workbook(io.BytesIO(zf.read("RaiseCode_2027_Comp_Calculator.xlsx")), data_only=False)
    assert len(wb.sheetnames) == 4, f"Expected 4 sheets, got {wb.sheetnames}"
    formula_count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    assert "#REF!" not in val, f"Broken formula: {val}"
    assert formula_count >= 30, f"Expected >= 30 formulas, found {formula_count}"

# Verify Gumroad cover & thumbnail dimensions
with Image.open(COVER_PATH) as im:
    assert im.size == (1280, 720), f"Cover size mismatch: {im.size}"
with Image.open(THUMB_PATH) as im:
    assert im.size == (600, 600), f"Thumbnail size mismatch: {im.size}"

print(f"PYTHON_BUNDLE_VERIFY_OK (ZIP={ZIP_PATH.stat().st_size}B, CSV=48 scripts, XLSX=4 sheets/{formula_count} formulas, PNGs OK)")
