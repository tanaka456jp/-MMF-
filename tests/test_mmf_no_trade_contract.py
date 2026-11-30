"""No-trade securities: source contracts, not Excel execution."""
from pathlib import Path
import unittest
ROOT = Path(__file__).resolve().parents[1]
SEC = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
ACCT = (ROOT / "source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8")
TRANSFER = (ROOT / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")
VALIDATE = SEC.split("Private Function MMF銘柄_無取引原本残高(", 1)[1].split("End Function", 1)[0]

class NoTradeContracts(unittest.TestCase):
    def test_original_balance_evidence_required(self):
        for fragment in ("dayNo <= closingDay", "Year(CDate(dayNo)) <> Year(CDate(closingDay))",
                         "For col = 6 To 9", "If qty <> baseQty", "If hits = 0 Then GoTo Invalid",
                         "balance.Cells(r, 11).Value2", "balance.Cells(r, 12).Value2"):
            self.assertIn(fragment, VALIDATE)
        self.assertIn("expected = MMF銘柄_無取引原本残高", SEC)

    def test_no_fake_trade_and_empty_review_supported(self):
        self.assertIn("If last > 5 Then", SEC)
        self.assertIn("If allTrades.Count > 0 Then", SEC)
        self.assertIn("If lastRow > headerRow Then", SEC)
        self.assertIn("If Not names.Exists(code) Then", SEC)
        self.assertIn("無取引の原本残高基準日がありません", SEC)
        self.assertIn("If rows.Count = 0 Then Exit Sub", SEC)

    def test_date_and_year_end_not_inferred(self):
        self.assertIn("無取引原本基準日", SEC)
        self.assertIn("If Year(CDate(dayNo)) <> yearNo", SEC)
        self.assertIn("If n = 0 And managed Then", ACCT)
        self.assertIn("無取引・原本基準日現在", ACCT)
        self.assertIn("MMF銘柄_無取引基準日(ws) <> closingDay", TRANSFER)

if __name__ == "__main__":
    unittest.main()
