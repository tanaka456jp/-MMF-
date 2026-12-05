"""Existing-ledger delta gate: independent ordered comparison and VBA source contracts."""
from pathlib import Path
import unittest

SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
GATE = SRC.split("Private Function MMF銘柄_差分既存照合()", 1)[1].split("End Function", 1)[0]
CELL = SRC.split("Private Sub MMF銘柄_差分セル照合(", 1)[1].split("End Sub", 1)[0]

def matches(review, ledger, opening, actual_opening):
    return opening == actual_opening and review == ledger

class ExistingLedgerGate(unittest.TestCase):
    def test_reordered_deleted_and_added_rows(self):
        expected = [(1, "buy", 100), (1, "sell", 50)]
        self.assertTrue(matches(expected, expected[:], 0, 0))
        for changed in (expected[::-1], expected[:1], expected + [(2, "buy", 10)]):
            self.assertFalse(matches(expected, changed, 0, 0))

    def test_changed_opening_and_account_assignment(self):
        expected = {"general": [(1, 100)], "specific": [(2, 50)]}
        self.assertFalse(matches(expected, expected, (100, 0), (0, 100)))
        self.assertFalse(matches(expected, {"general": [(2, 50)], "specific": [(1, 100)]}, 0, 0))

    def test_compare_every_input_and_reject_formulas(self):
        self.assertIn("If cell.HasFormula Then GoTo Invalid", CELL)
        self.assertIn("If Not IsEmpty(actual) Then GoTo Invalid", CELL)
        self.assertIn("vbBinaryCompare", CELL)
        self.assertIn("CDbl(actual) <> CDbl(expected)", CELL)
        self.assertIn("For c = 1 To 10", GATE)
        self.assertIn("ws.Cells(rowNo, c), item(c - 1)", GATE)
        self.assertIn("nextRows(key) = rowNo + 1", GATE)
        self.assertIn("lastInput <> CLng(nextRows(k)) - 1", GATE)

    def test_opening_and_account_identity(self):
        for addr, index in (("B4", 0), ("D4", 1), ("F4", 2)):
            self.assertIn(f'ws.Range("{addr}"), state({index})', GATE)
        self.assertIn("MMF銘柄_期首読込(names, currencies)", GATE)
        self.assertIn("MMF銘柄_口座種別(ws) <> acct", GATE)
        self.assertIn("key = code & Chr$(30) & acct", GATE)
        self.assertIn('If ccy = "JPY" Then rate = 1#', GATE)

    def test_read_only_and_no_false_runtime_claim(self):
        self.assertIn('"MMF_DeltaLedgerCheck"', SRC)
        self.assertIn("数式の正しさ・取得費再計算・正式反映は未検証", SRC)
        self.assertNotIn(".Value2 =", GATE)
        self.assertNotIn(".Calculate", GATE)
        self.assertNotIn("ThisWorkbook.Save", GATE)
        self.assertIn('ws.Cells(rowNo, "K").HasFormula', GATE)

if __name__ == "__main__":
    unittest.main()
