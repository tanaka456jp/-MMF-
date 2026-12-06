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


def worksheet_xml(records, formula=None, *, protected=True):
    out = ET.Element("worksheet")
    if protected:
        ET.SubElement(out, "sheetProtection", sheet="1")
    data = ET.SubElement(out, "sheetData")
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
    return ET.tostring(out, encoding="utf-8")


def write_journal(path, rows, formula=None, *, projections=None, archive=None):
    schema = (None, None, None, "口座台帳 v1") if projections is not None else ()
    records = [
        (REFERENCE.TITLE,), ("銘柄コード", "SYNTH", *schema), ("銘柄名", "Synthetic USD"),
        ("通貨", "USD", "移管基準日", D(45001)), REFERENCE.HEADERS, *rows,
    ]
    sheets = {REFERENCE.SHEET: worksheet_xml(records, formula)}
    hidden = set()
    if archive is not None:
        prefix = "M0002_"
        members = [REFERENCE.SHEET, "移管履歴候補", "統合口座別まとめ"]
        archived = [*records]
        archived[1] = ("銘柄コード", "SYNTH-ARCHIVE", *schema)
        sheets[prefix + REFERENCE.SHEET] = worksheet_xml(archived)
        sheets[prefix + members[1]] = worksheet_xml(
            [(REFERENCE.SOURCE_JOURNAL_TITLE,), (None, "SYNTH-ARCHIVE"), (None, "Synthetic USD"), (None, "USD")],
            protected=archive != "unprotected_journal",
        )
        if archive != "missing_summary":
            sheets[prefix + members[2]] = worksheet_xml(
                [(REFERENCE.SAVED_SUMMARY_TITLE,), ("Synthetic USD",), ("USD",)],
                protected=archive != "unprotected_summary",
            )
        code = "SYNTH" if archive == "duplicate_active" else "SYNTH-ARCHIVE"
        sheets[REFERENCE.SCOPE_CATALOG] = worksheet_xml([
            (REFERENCE.SCOPE_TITLE,), ("銘柄コード", "保管接頭辞", "保管したシート名"),
            (code, prefix, "\n".join(members)),
        ])
        hidden = {REFERENCE.SCOPE_CATALOG, *(prefix + role for role in members)}
    for name, projection in (projections or {}).items():
        sheets[name] = worksheet_xml(projection)
    with ZipFile(path, "w") as package:
        workbook = ET.Element("workbook", {"xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"})
        catalog = ET.SubElement(workbook, "sheets")
        relations = ET.Element("Relationships")
        for index, (name, sheet) in enumerate(sheets.items(), 1):
            rel = f"rId{index}"
            target = f"worksheets/sheet{index}.xml"
            attributes = {"name": name, "r:id": rel}
            if name in hidden:
                attributes["state"] = "veryHidden"
            ET.SubElement(catalog, "sheet", attributes)
            ET.SubElement(relations, "Relationship", Id=rel, Type="urn:test/worksheet", Target=target)
            package.writestr(f"xl/{target}", sheet)
        package.writestr("xl/workbook.xml", ET.tostring(workbook, encoding="utf-8"))
        package.writestr("xl/_rels/workbook.xml.rels", ET.tostring(relations, encoding="utf-8"))


def bare_transfer_views():
    headers = (
        "日付", "同日順", "種別", "口座", "数量増減", "残高数量", "外貨取得費残高",
        "円貨取得費残高", "口座内取得単価（円）", "外貨譲渡損益", "円貨譲渡損益",
        "取引外貨額", "取引円貨額", "証跡・台帳参照", "約定ID", "収録範囲",
    )
    result = {}
    for account, opening, move, balance in (
        ("特定口座", (20, 40, 2000, 100), -10, (10, 20, 1000, 100)),
        ("一般口座", (0, 0, 0, None), 10, (10, 20, 1000, 100)),
    ):
        result[f"統合{account}台帳"] = [
            ("統合口座台帳（申告資料不可）",),
            (account, "SYNTH", "USD"),
            ("統合済み履歴を表示。移管・追加は銘柄一覧から実行してください。",),
            (),
            headers,
            (45001, 0, REFERENCE.BOUNDARY, account, None, *opening, *([None] * 6), REFERENCE.OPENING_SCOPE),
            (45002, 1, "TRANSFER", account, move, *balance, None, None, 20, 1000, "synthetic", None, REFERENCE.TRANSFER_SCOPE),
        ]
    return result


class TransferReplayTest(unittest.TestCase):
    def test_archived_and_active_scopes_replay_without_an_excel_session(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "example.xlsx"
            write_journal(path, scenario(), archive="valid")
            self.assertEqual(REFERENCE.verify_workbook(path), (12, 2, 0, 2))
            for defect in ("missing_summary", "duplicate_active", "unprotected_journal", "unprotected_summary"):
                with self.subTest(defect=defect):
                    write_journal(path, scenario(), archive=defect)
                    with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "scope|protection"):
                        REFERENCE.verify_workbook(path)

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

    def test_saved_receipt_column_matches_protected_original_receipt(self):
        rows = scenario()
        source = {"B2": "SYNTH", "B5": D(45002), "K10": REFERENCE.SOURCE_RECEIPT_HEADER, "K11": D(45005)}
        cells = {"B2": "SYNTH", "T5": REFERENCE.SAVED_RECEIPT_HEADER, "T11": D(45005)}
        REFERENCE.verify_saved_receipts(cells, rows, source)
        for modified in ({"T11": D(45006)}, {"T11": None}, {"T5": None}, {"T10": D(45005)}):
            with self.subTest(modified=modified), self.assertRaisesRegex(REFERENCE.LedgerMismatch, "receipt"):
                REFERENCE.verify_saved_receipts({**cells, **modified}, rows, source)
        for modified in ({"K11": D(45002)}, {"K11": None}, {"K11": "45005"}):
            with self.subTest(modified=modified), self.assertRaisesRegex(REFERENCE.LedgerMismatch, "receipt"):
                REFERENCE.verify_saved_receipts(cells, rows, {**source, **modified})
        event = list(rows[4])
        event[17] = "synthetic [受渡日 2023-03-20] 旧版の備考"
        rows[4] = tuple(event)
        REFERENCE.verify_saved_receipts({"B2": "SYNTH"}, rows, {})
        self.assertEqual(REFERENCE.verify("USD", D(45001), rows), (6, 1, 0))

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

    def test_independent_account_views_and_rejection_of_extra_figures(self):
        rows = [
            row(45001, 0, REFERENCE.BOUNDARY, None, (20, 40, 2000), (0, 0, 0), None),
            row(45002, 1, "TRANSFER", "特定口座", (10, 20, 1000), (10, 20, 1000), 100,
                amounts=(10, 20, 1000), evidence=True),
        ]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "synthetic-project.xlsm"
            projections = bare_transfer_views()
            write_journal(path, rows, projections=projections)
            self.assertEqual(REFERENCE.verify(*REFERENCE.read_ledger(path)), (2, 1, 0))
            ordinary = projections["統合一般口座台帳"]
            ordinary[-1] += (999,)
            write_journal(path, rows, projections=projections)
            with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "projection cells"):
                REFERENCE.read_ledger(path)
            projections.pop("統合一般口座台帳")
            write_journal(path, rows, projections=projections)
            with self.assertRaisesRegex(REFERENCE.LedgerMismatch, "projection pair"):
                REFERENCE.read_ledger(path)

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
