"""Opening carry-forward import safety contracts; not Excel runtime tests."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SEC = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
LOAD = SEC.split("Public Sub MMF銘柄_繰越読込()", 1)[1].split("End Sub", 1)[0]

class CarryLoadContracts(unittest.TestCase):
    def test_read_only_and_no_macros(self):
        self.assertIn("Application.AutomationSecurity = 3", LOAD)
        self.assertIn("UpdateLinks:=0, ReadOnly:=True", LOAD)
        self.assertIn("priorBook.Close SaveChanges:=False", LOAD)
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
        self.assertIn("If used.Exists(key) Or Not records.Exists(key)", LOAD)
        self.assertIn("If used.Count <> records.Count", LOAD)
        self.assertIn("Abs(CDbl(totals(code)) - refQty) > 0.000001", LOAD)
        self.assertIn('ccy = "JPY" And fx <> yen', LOAD)

    def test_no_overwrite_or_automatic_confirmation(self):
        self.assertIn('CountA(ws.Range("E5:H" & last)) <> 0', LOAD)
        self.assertIn("計算済みブックには転記しません", LOAD)
        self.assertIn("vbDefaultButton2", LOAD)
        self.assertIn('ws.Range("E5:G" & last).Value2 = staged', LOAD)
        self.assertNotIn('ws.Range("H5', LOAD)
        self.assertLess(LOAD.index("If used.Count <> records.Count"), LOAD.index('ws.Range("E5:G" & last).Value2 = staged'))
        self.assertIn('If started And Not committed Then ws.Range("E5:G" & last).ClearContents', LOAD)
        self.assertIn('"MMF_CarryLoad"', SEC)

if __name__ == "__main__":
    unittest.main()
