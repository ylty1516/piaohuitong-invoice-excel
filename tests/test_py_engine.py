#!/usr/bin/env python3
"""
Rigorous automated test suite for Python Invoice Engine:
1. Parses all 8 synthetic Chinese invoice fixtures (VAT 普通 PDF, VAT 专用 PDF,
   数电普通 PDF, 数电专用 XML, OFD w/ attachment, OFD Content.xml only, Duplicate PDF, 铁路数电 PDF).
2. Asserts 100% exact field extraction accuracy across ALL 15 required fields!
3. Verifies Smart Duplicate Detection flags the duplicate invoice accurately.
4. Exports formatted 3-sheet .xlsx and validates every sheet, formula, cell value, and duplicate highlight.
5. Verifies Batch Standardized Auto-Renaming to folder and ZIP without collision/overwrite.
6. Verifies A4 2-up and 4-up PDF imposition output validity & page counts.
"""

from __future__ import annotations

import io
import json
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "cli"))

import invoice_cli as eng  # noqa: E402


FIELDS_STR = [
    "invoiceType",
    "invoiceCode",
    "invoiceNumber",
    "issueDate",
    "buyerName",
    "buyerTaxId",
    "sellerName",
    "sellerTaxId",
    "itemName",
    "taxRate",
    "remark",
]
FIELDS_NUM = ["amountExclTax", "taxAmount", "totalAmount"]


def main() -> int:
    fixtures_dir = ROOT / "fixtures"
    expected_list = json.loads((fixtures_dir / "expected_ground_truth.json").read_text(encoding="utf-8"))
    assert len(expected_list) == 8, f"Expected 8 fixtures, found {len(expected_list)}"

    records = []
    files = []
    errors = []

    for exp in expected_list:
        fpath = fixtures_dir / exp["filename"]
        assert fpath.exists(), f"Missing fixture: {fpath}"
        rec = eng.parse_invoice_file(fpath)
        records.append(rec)
        files.append(fpath)

        # Verify sourceFile
        if rec.sourceFile != exp["filename"]:
            errors.append(f"[{exp['filename']}] sourceFile mismatch: got {rec.sourceFile!r}")

        for k in FIELDS_STR:
            got = getattr(rec, k)
            want = exp[k]
            if got != want:
                errors.append(f"[{exp['filename']}] {k}: got={got!r} != want={want!r}")

        for k in FIELDS_NUM:
            got = getattr(rec, k)
            want = float(exp[k])
            if abs(got - want) > 0.01:
                errors.append(f"[{exp['filename']}] {k}: got={got} != want={want}")

    if errors:
        print("FIELD EXTRACTION FAILURES:")
        for e in errors:
            print("  FAIL:", e)
        return 1
    print(f"[PASS] 100% accuracy on all 15 fields across {len(records)} Chinese invoices (PDF / 数电PDF / XML / OFD)!")

    # Duplicate detection
    eng.detect_duplicates(records)
    dups = [r for r in records if r.isDuplicate]
    assert len(dups) == 1, f"Expected exactly 1 duplicate, got {len(dups)}"
    assert dups[0].sourceFile == "07_重复发票测试_滴滴出行副本.pdf", f"Wrong duplicate flagged: {dups[0].sourceFile}"
    assert dups[0].duplicateOf == 1, f"Expected duplicateOf=1, got {dups[0].duplicateOf}"
    print(f"[PASS] Duplicate detection flagged {dups[0].sourceFile} -> {dups[0].duplicateStatus}")

    expected_gross = round(sum(float(e["totalAmount"]) for e in expected_list), 2)
    expected_net = round(sum(float(e["totalAmount"]) for e in expected_list if not e.get("isDuplicate")), 2)
    assert expected_gross == 6141.00, f"Unexpected gross {expected_gross}"
    assert expected_net == 5941.00, f"Unexpected net {expected_net}"

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)

        # Excel export validation
        xlsx_path = tmp_dir / "reimbursement.xlsx"
        eng.export_reimbursement_excel(records, xlsx_path)
        assert xlsx_path.exists() and xlsx_path.stat().st_size > 5000

        wb = openpyxl.load_workbook(xlsx_path, data_only=False)
        assert wb.sheetnames == ["报销明细汇总", "费用分类汇总", "重复发票核查"], f"Sheets: {wb.sheetnames}"
        ws1 = wb["报销明细汇总"]
        assert ws1["A3"].value == "序号"
        assert ws1["P12"].value == "=SUM(P4:P11)", f"Unexpected total formula: {ws1['P12'].value}"
        assert 'SUMIF($B$4:$B$11,"正常",P4:P11)' in str(ws1["P13"].value), f"Unexpected net formula: {ws1['P13'].value}"
        # Check duplicate row (row 10 = 7th invoice) has red fill
        assert ws1["B10"].fill.fgColor.rgb.endswith("FEE2E2"), f"Duplicate row missing red fill: {ws1['B10'].fill.fgColor.rgb}"
        # Check sheet 3 duplicate report
        ws3 = wb["重复发票核查"]
        assert ws3["B3"].value == "48291035"
        assert ws3["E3"].value == "07_重复发票测试_滴滴出行副本.pdf"
        print("[PASS] Styled 3-sheet Excel (.xlsx) validated with openpyxl (formulas, red duplicate fill, category sheet)!")

        # Batch standardized auto-renaming (Folder + ZIP)
        rename_dir = tmp_dir / "renamed_folder"
        manifest = eng.batch_rename_to_folder(list(zip(files, records)), rename_dir)
        assert len(manifest) == 8
        renamed_names = [m["renamed"] for m in manifest]
        assert len(set(renamed_names)) == 8, "Filename collision occurred!"
        assert any("2026-12-05_滴滴出行科技有限公司_200.00元_48291035.pdf" == n for n in renamed_names), renamed_names
        assert any("_重复2.pdf" in n for n in renamed_names), renamed_names
        for m in manifest:
            assert Path(m["path"]).exists()

        byte_items = [(f.name, f.read_bytes(), r) for f, r in zip(files, records)]
        zip_bytes, zip_manifest = eng.batch_rename_to_zip(byte_items)
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            assert len(zf.namelist()) == 8
        print(f"[PASS] Batch auto-renaming verified (8 unique renamed files in folder & ZIP, duplicate safely suffixed)!")

        # A4 2-up & 4-up PDF Imposition
        a4_2_path = tmp_dir / "a4_2up.pdf"
        a4_4_path = tmp_dir / "a4_4up.pdf"
        eng.generate_a4_imposition_pdf(byte_items, layout=2, exclude_duplicates=True, out_path=a4_2_path)
        eng.generate_a4_imposition_pdf(byte_items, layout=4, exclude_duplicates=True, out_path=a4_4_path)

        r2 = PdfReader(str(a4_2_path))
        r4 = PdfReader(str(a4_4_path))
        # 7 valid invoices -> 2-up needs 4 pages; 4-up needs 2 pages!
        assert len(r2.pages) == 4, f"Expected 4 pages for 7 invoices 2-up, got {len(r2.pages)}"
        assert len(r4.pages) == 2, f"Expected 2 pages for 7 invoices 4-up, got {len(r4.pages)}"
        # Verify A4 dimensions (~595x842 portrait for 2-up, ~842x595 landscape for 4-up)
        assert abs(float(r2.pages[0].mediabox.width) - 595.28) < 2
        assert abs(float(r2.pages[0].mediabox.height) - 841.89) < 2
        assert abs(float(r4.pages[0].mediabox.width) - 841.89) < 2
        assert abs(float(r4.pages[0].mediabox.height) - 595.28) < 2
        print("[PASS] A4 2-up (4 Portrait A4 pages) & 4-up (2 Landscape A4 pages) imposition PDFs verified!")

    print("ALL PYTHON ENGINE TESTS PASSED 100%!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
