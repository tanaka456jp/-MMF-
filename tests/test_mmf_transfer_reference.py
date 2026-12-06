"""Independent replay regressions with small local synthetic ledgers."""
from decimal import Decimal as D
import importlib.util
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

SCRIPT = Path(__file__).resolve().parents[1] / "scripts/Verify-MmfTransferLedger.py"
SPEC = importlib.util.spec_from_file_location("transfer_reference", SCRIPT)
REFERENCE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(REFERENCE)


def row(day, order, kind, account, specific, general, unit, *, profit=(None, None),
        amounts=(None, None, None), evidence=False):
    if kind in (REFERENCE.OPENING, REFERENCE.BOUNDARY):
        scope = REFERENCE.OPENING_SCOPE
    else:
        scope = REFERENCE.HISTORICAL_SCOPE if kind in REFERENCE.HISTORICAL else REFERENCE.TRANSFER_SCOPE
    values = (
        day, order, kind, account, *specific, *general, unit, *profit, scope,
        *amounts, "synthetic" if evidence else None, None,
    )
    return tuple(D(v) if isinstance(v, int) else v for v in values)


def scenario():
    return [
        row(45000, 0, REFERENCE.OPENING, None, (60, 120, 12000), (0, 0, 0), None),
        row(45000, 12, "既存買付", "一般口座", (60, 120, 12000), (40, 120, 8000), 200,
            amounts=(40, 120, 8000), evidence=True),
        row(45001, 0, REFERENCE.BOUNDARY, None, (60, 120, 12000), (40, 120, 8000), 200),
        row(45002, 1, "TRANSFER", "特定口座", (40, 80, 8000), (60, 160, 12000), 200,
            amounts=(20, 40, 4000), evidence=True),
        row(45002, 2, "SELL", "一般口座", (40, 80, 8000), (0, 0, 0), None,
            profit=(20, 3500), amounts=(60, 180, 15500), evidence=True),
        row(45003, 1, "BUY", "特定口座", (90, 130, 15000), (0, 0, 0), None,
            amounts=(50, 50, 7000), evidence=True),
    ]


def write_journal(path, rows, formula=None):
    out = ET.Element("worksheet")
    ET.SubElement(out, "sheetProtection", sheet="1")
    data = ET.SubElement(out, "sheetData")
    records = [
        (REFERENCE.TITLE,), ("銘柄コード", "SYNTH"), ("銘柄名", "Synthetic USD"),
        ("通貨", "USD", "移管基準日", D(45001)), REFERENCE.HEADERS, *rows,
    ]
    for i, values in enumerate(records, 1):
        target = ET.SubElement(data, "row", r=str(i))
        for j, value in enumerate(values):
            if value is None:
                continue
            ref = f"{chr(65 + j)}{i}"
            cell = ET.SubElement(target, "c", r=ref)
            if isinstance(value, str):
                cell.set("t", "inlineStr")
                ET.SubElement(ET.SubElement(cell, "is"), "t").text = value
            else:
                ET.SubElement(cell, "v").text = str(value)
            if ref == formula:
                ET.SubElement(cell, "f").text = "1+1"
    book = (
        '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{REFERENCE.SHEET}" r:id="rId1"/></sheets></workbook>'
    )
    relations = (
        '<Relationships><Relationship Id="rId1" Type="urn:test/worksheet" '
        'Target="worksheets/sheet1.xml"/></Relationships>'
    )
    with ZipFile(path, "w") as package:
        package.writestr("xl/workbook.xml", book)
        package.writestr("xl/_rels/workbook.xml.rels", relations)
        package.writestr("xl/worksheets/sheet1.xml", ET.tostring(out, encoding="utf-8"))


class TransferReplayTest(unittest.TestCase):
    def test_both_accounts_same_day_sale_and_general_zero(self):
        self.assertEqual(REFERENCE.verify("USD", D(45001), scenario()), (6, 1, 0))

    def test_modified_amounts_and_missing_proof_are_rejected(self):
        for position, column, value in ((6, "G", D(8100)), (11, "L", D(7)), (17, "R", None)):
            with self.subTest(column=column):
                rows = scenario()
                event = list(rows[3])
                event[position] = value
                rows[3] = tuple(event)
                with self.assertRaisesRegex(REFERENCE.LedgerMismatch, f"{column}9"):
                    REFERENCE.verify("USD", D(45001), rows)

    def test_fractional_sale_and_roundoff_are_detected_and_counted(self):
        rows = scenario()[:4]
        # Before the sale 60 units hold 160 foreign and 12,000 yen.
        rows.append(row(45002, 2, "SELL", "一般口座", (40, 80, 8000), (50, D("133.3333333333333"), 10000), 200,
                        profit=(D("3.33333333333333"), 500), amounts=(10, 30, 2500), evidence=True))
        self.assertEqual(REFERENCE.verify("USD", D(45001), rows), (5, 1, 2))

    def test_legacy_partial_sale_keeps_rounded_carry_into_transfer(self):
        rows = [
            row(45000, 0, REFERENCE.OPENING, None, (2, 4, 100), (3, 100, 100), D("33.3333333333333")),
            row(45000, 12, "既存売付", "一般口座", (2, 4, 100), (2, D("66.6666666666667"), 67), D("33.5"),
                profit=(None, 17), amounts=(1, 40, 50), evidence=True),
            row(45001, 0, REFERENCE.BOUNDARY, None, (2, 4, 100), (2, D("66.6666666666667"), 67), D("33.5")),
            row(45002, 1, "TRANSFER", "特定口座", (1, 2, 50), (3, D("68.6666666666667"), 117), 39,
                amounts=(1, 2, 50), evidence=True),
        ]
        self.assertEqual(REFERENCE.verify("USD", D(45001), rows), (4, 1, 4))
        invalid = list(rows[1])
        invalid[12] = D("16.6666666666667")
        rows[1] = tuple(invalid)
        with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "M7"):
            REFERENCE.verify("USD", D(45001), rows)

    def test_historical_half_yen_rounds_up_without_intermediate_division(self):
        initial = (14, 119, 119)
        carried = (13, D("110.5"), 110)
        rows = [
            row(45000, 0, REFERENCE.OPENING, None, (2, 4, 100), initial, D("8.5")),
            row(45000, 12, "既存売付", "一般口座", (2, 4, 100), carried, D("8.46153846153846"),
                profit=(None, 6), amounts=(1, 15, 15), evidence=True),
            row(45001, 0, REFERENCE.BOUNDARY, None, (2, 4, 100), carried, D("8.46153846153846")),
            row(45002, 1, "TRANSFER", "特定口座", (1, 2, 50), (14, D("112.5"), 160), D("11.4285714285714"),
                amounts=(1, 2, 50), evidence=True),
        ]
        self.assertEqual(REFERENCE.verify("USD", D(45001), rows), (4, 1, 3))

    def test_monotonic_order_oversale_and_invalid_jpy_are_rejected(self):
        for pos, value, failure in ((1, D(1), "order"), (14, D(61), "oversale")):
            rows = scenario()
            event = list(rows[4])
            event[pos] = value
            rows[4] = tuple(event)
            with self.assertRaisesRegex(REFERENCE.LedgerMismatch, failure):
                REFERENCE.verify("USD", D(45001), rows)
        with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "JPY amount mismatch"):
            REFERENCE.verify("JPY", D(45001), scenario())

    def test_roundoff_cannot_make_an_impossible_partial_transfer_valid(self):
        rows = scenario()[:3]
        rows.append(row(45002, 1, "TRANSFER", "特定口座", (40, D("1e-13"), 8000), (60, 240, 12000), 200,
                        amounts=(20, 120, 4000), evidence=True))
        with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "invalid balance at E9"):
            REFERENCE.verify("USD", D(45001), rows)

    def test_zero_cost_purchase_cannot_pass_by_matching_balances(self):
        rows = scenario()
        rows[-1] = row(45003, 1, "BUY", "特定口座", (90, 80, 8000), (0, 0, 0), None,
                       amounts=(50, 0, 0), evidence=True)
        with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "purchase consideration"):
            REFERENCE.verify("USD", D(45001), rows)

    def test_argument_error_does_not_print_customer_paths(self):
        proc = subprocess.run([sys.executable, "-B", str(SCRIPT), "private", "account.xlsm"],
                              capture_output=True, text=True)
        self.assertEqual(proc.returncode, 2)
        self.assertNotIn("private", proc.stderr)
        self.assertNotIn("account.xlsm", proc.stderr)

    def test_read_only_file_and_formula_rejection(self):
        with tempfile.TemporaryDirectory() as folder:
            work = Path(folder) / "synthetic.xlsm"
            write_journal(work, scenario())
            start = work.read_bytes()
            proc = subprocess.run([sys.executable, "-B", str(SCRIPT), str(work)], check=True,
                                  capture_output=True, text=True)
            self.assertEqual(proc.stdout.strip(), "PASS: rows=6, transfers=1, representational_differences=0")
            self.assertEqual(work.read_bytes(), start)
            write_journal(work, scenario(), formula="G9")
            proc = subprocess.run([sys.executable, "-B", str(SCRIPT), str(work)], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 1)
            self.assertIn("formula", proc.stderr)
            self.assertNotIn(folder, proc.stderr)


if __name__ == "__main__":
    unittest.main()
