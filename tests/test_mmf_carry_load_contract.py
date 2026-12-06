"""Opening carry-forward import safety contracts; not Excel runtime tests."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SEC = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
LOAD = SEC.split("Public Sub MMF銘柄_繰越読込()", 1)[1].split("End Sub", 1)[0]

class CarryLoadContracts(unittest.TestCase):
    def test_read_only_and_no_macros(self):
        self.assertIn("Application.AutomationSecurity = 3", LOAD)
        self.assertIn("Set sourceView = MMF原本_保護ビューで開く(CStr(file))", LOAD)
        self.assertIn("MMF原本_保護ビューを閉じる(sourceView)", LOAD)
        self.assertIn("Application.AutomationSecurity = oldSecurity", LOAD)
        self.assertIn("src.Cells(r, c).HasFormula", LOAD)

    def test_single_year_and_previous_year_end(self):
        self.assertIn("Year(CDate(dayNo)) <> yearNo", LOAD)
        self.assertIn("DateSerial(yearNo - 1, 12, 31)", LOAD)
        self.assertIn('priorBook.Worksheets("繰越候補_" & CStr(yearNo))', LOAD)
        self.assertIn("dayNo > closingDay", LOAD)

    def test_exact_pair_and_quantity_match(self):
        self.assertIn("key = code & Chr$(30) & acct", LOAD)
        self.assertIn("If records.Exists(key)", LOAD)
        self.assertIn("If used.Exists(key)", LOAD)
        self.assertIn("If Not records.Exists(key)", LOAD)
        self.assertIn("For Each k In targetCodes.Keys", LOAD)
        self.assertIn("Abs(CDbl(totals(code)) - refQty) > 0.000001", LOAD)
        self.assertIn('ccy = "JPY" And fx <> yen', LOAD)

    def test_new_security_requires_zero_opening(self):
        self.assertIn("If refQty <> 0# Then", LOAD)
        self.assertIn("entry = Array(label, ccy, 0#, 0#, 0#)", LOAD)
        self.assertIn("newCount = newCount + 1", LOAD)

    def test_omitted_security_requires_zero_prior_balance(self):
        self.assertIn("If Not targetCodes.Exists(code) Then", LOAD)
        self.assertIn("If CDbl(totals(code)) <> 0# Then", LOAD)
        self.assertIn("無取引銘柄の残高確認が必要です", LOAD)
        self.assertIn("retiredCount = retiredCount + 1", LOAD)

    def test_both_accounts_and_consistent_metadata_required(self):
        for obj in ("records", "used"):
            for account in ("一般口座", "特定口座"):
                self.assertIn(f'{obj}.Exists(code & Chr$(30) & "{account}")', LOAD)
        self.assertIn("entry(0) <> other(0) Or entry(1) <> other(1)", LOAD)
        self.assertIn("other(0) <> label Or other(1) <> ccy Or other(2) <> refQty", LOAD)

    def test_no_overwrite_or_automatic_confirmation(self):
        self.assertIn('CountA(ws.Range("E5:H" & last)) <> 0', LOAD)
        self.assertIn("計算済みブックには転記しません", LOAD)
        self.assertIn("vbDefaultButton2", LOAD)
        self.assertIn('ws.Range("E5:G" & last).Value2 = staged', LOAD)
        self.assertNotIn('ws.Range("H5', LOAD)
        self.assertLess(LOAD.index("If Not targetCodes.Exists(code) Then"), LOAD.index('ws.Range("E5:G" & last).Value2 = staged'))
        self.assertIn('If started And Not committed Then ws.Range("E5:G" & last).ClearContents', LOAD)
        self.assertIn('"MMF_CarryLoad"', SEC)

if __name__ == "__main__":
    unittest.main()
