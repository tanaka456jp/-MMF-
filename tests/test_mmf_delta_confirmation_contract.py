"""Independent delta confirmation model and source contracts (no Excel runtime)."""
import unittest
from pathlib import Path
from decimal import Decimal as D
SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
PREVIEW = SRC.split("Public Sub MMF銘柄_差分候補()", 1)[1].split("End Sub", 1)[0]
STATE = SRC.split("Private Function MMF銘柄_差分入力状態(", 1)[1].split("End Function", 1)[0]
CHECK = SRC.split("Public Sub MMF銘柄_差分入力確認()", 1)[1].split("End Sub", 1)[0]

def ready(ccy, account, fx, yen, mode, rate, confirmed):
    if account not in ("general", "specific") or fx <= 0 or yen < 0 or rate < 0:
        return False
    if mode not in ("", "TTS", "TTB", "TTM"):
        return False
    if ccy == "JPY" and (yen != fx or rate not in (0, 1)):
        return False
    if ccy != "JPY" and yen == 0 and rate == 0 and mode == "":
        return False
    return confirmed

class DeltaConfirmation(unittest.TestCase):
    def test_foreign_currency_requires_account_amount_and_conversion(self):
        self.assertFalse(ready("USD", "", 100, 15000, "", 0, True))
        self.assertFalse(ready("USD", "general", 100, 0, "", 0, True))
        self.assertFalse(ready("USD", "general", 100, 15000, "", 0, False))
        self.assertTrue(ready("USD", "specific", 100, 0, "TTM", 0, True))
        self.assertTrue(ready("USD", "general", 100, 0, "", D("150.5"), True))

    def test_yen_requires_consistent_values(self):
        self.assertFalse(ready("JPY", "general", 100, 99, "", 1, True))
        self.assertFalse(ready("JPY", "general", 100, 100, "", 2, True))
        self.assertTrue(ready("JPY", "general", 100, 100, "", 1, True))

    def test_only_unique_new_rows_editable(self):
        self.assertIn('If data(n, 1) = "追加候補・未確認" Then', PREVIEW)
        self.assertIn('out.Cells.Locked = True', PREVIEW)
        self.assertIn('out.Range("S" & n + 4 & ":W" & n + 4)', PREVIEW)
        self.assertIn('.Locked = False', PREVIEW)
        self.assertIn('ws.Range("S" & r & ":W" & r)', CHECK)
        self.assertIn('ws.Cells(r, col).HasFormula', CHECK)

    def test_preserve_original_fields_and_no_commit(self):
        for field in ("原本円貨額", "受渡日", "原本金額欄", "原本備考", "元シート", "原本行"):
            self.assertIn(field, PREVIEW)
        self.assertIn('a(r, 7) = MMF銘柄_数値(a(r, 7))', PREVIEW)
        self.assertIn('a(r, 8) = MMF銘柄_差分日(a(r, 8))', PREVIEW)
        self.assertIn('confirmed <> "確認済"', STATE)
        self.assertIn('yen <> fx Or (rate <> 0# And rate <> 1#)', STATE)
        self.assertIn('yen = 0# And rate = 0# And fxType = ""', STATE)
        self.assertIn("現行台帳との照合・再計算・正式反映は未実施", CHECK)
        self.assertNotIn("ThisWorkbook.Save", CHECK)
        self.assertNotIn(".Value2 =", CHECK)

if __name__ == "__main__":
    unittest.main()
