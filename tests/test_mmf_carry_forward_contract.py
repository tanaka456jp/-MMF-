"""Carry-forward preview contracts; no Excel runtime or client data."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SEC = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
TRANSFER = (ROOT / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")
PREVIEW = SEC.split("Public Sub MMF銘柄_繰越候補()", 1)[1].split("End Sub", 1)[0]
BALANCE = TRANSFER.split("Public Function MMF繰越_口座残高(", 1)[1].split("End Function", 1)[0]

class CarryForwardContracts(unittest.TestCase):
    def test_year_end_and_future_transactions(self):
        self.assertIn("DateSerial(yearNo - 1, 12, 31)", PREVIEW)
        self.assertIn("If lastDate > closingDay Then", BALANCE)
        self.assertIn("Month(CDate(closingDay)) <> 12", BALANCE)
        self.assertIn("Day(CDate(closingDay)) <> 31", BALANCE)
        self.assertIn("state = MMF移管_最新残高(ws, lastDate)", BALANCE)

    def test_each_security_and_account_kept_separate(self):
        self.assertIn("For r = FIRST_INDEX To last", PREVIEW)
        self.assertIn("For c = 4 To 5", PREVIEW)
        self.assertIn('IIf(c = 4, "一般口座", "特定口座")', PREVIEW)
        self.assertIn("MMF銘柄_登録行(ws) <> r", PREVIEW)
        self.assertIn("state(0), state(1), state(2), Empty, closingDay", PREVIEW)
        self.assertIn('ccy = "JPY" And state(1) <> state(2)', BALANCE)

    def test_preflight_and_no_overwrite(self):
        self.assertLess(PREVIEW.index("state = MMF繰越_口座残高"), PREVIEW.index("Set out = ThisWorkbook.Worksheets.Add"))
        self.assertIn("同年の候補シートが既にあります", PREVIEW)
        self.assertIn("out.Delete", PREVIEW)
        self.assertNotIn("ws.Range(\"B4\").Value2 =", PREVIEW)
        self.assertNotIn("ThisWorkbook.Save", PREVIEW)
        self.assertIn("未反映・申告資料不可", PREVIEW)
        self.assertIn("期首確認欄へは自動転記しません", PREVIEW)

    def test_button_and_confirmation_not_implied(self):
        self.assertIn('"MMF_CarryPreview"', SEC)
        self.assertIn('"MMF銘柄_繰越候補"', SEC)
        self.assertIn('"未確認・候補"', PREVIEW)
        self.assertIn("前年末までの資料収録", PREVIEW)
        self.assertIn("Application.EnableEvents = oldEvents", PREVIEW)

if __name__ == "__main__":
    unittest.main()
