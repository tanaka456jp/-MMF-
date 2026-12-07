"""Mixed full-history trial, no Excel runtime claim."""
from pathlib import Path
from decimal import Decimal as D
import unittest
S=(Path(__file__).resolve().parents[1]/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
T=S.split("Private Function MMF銘柄_新規差分試算本体()",1)[1].split("End Function",1)[0]
M=S.split("Private Sub MMF銘柄_混在既存試算(",1)[1].split("End Sub",1)[0]
E=S.split("Private Sub MMF銘柄_新規反映複製(",1)[1].split("End Sub",1)[0]
X=S.split("Private Sub MMF銘柄_混在複製追記(",1)[1].split("End Sub",1)[0]
class Mixed(unittest.TestCase):
    def test_one_history_after_both_trials(self):
        self.assertLess(T.index("MMF銘柄_混在既存試算"),T.index("historyCount = MMF銘柄_差分履歴検証"))
        self.assertIn("additions.Add key, rows",M)
        self.assertIn("If appended.Count = 0 Then Exit Sub",M)
    def test_old_results_and_independent_append(self):
        self.assertIn('ws.Range("K12:Y" & oldLast).Value2',M)
        self.assertIn("MMF銘柄_差分追記検証",M)
        self.assertIn("既存残高基準日以前の追加は禁止",M)
        self.assertIn("candidate.Cells(er, 29).Value2, total",M)
        self.assertIn("MMF銘柄_差分まとめ検証(ix, ledgers, appended, created, offset)",M)
    def test_copy_only(self):
        self.assertIn("If copyBook Is ThisWorkbook Then",X)
        self.assertIn("src.Range(addr).Copy Destination:=target.Range(addr)",X)
        self.assertIn("MMF銘柄_混在複製追記(copyBook, existingPlan)",E)
        self.assertLess(E.index("For Each k In existingPlan.Keys"),E.index("fs.MoveFile partialPath, finalPath"))
        self.assertNotIn("ThisWorkbook.Save",X)
    def test_independent_mixed_account_expectations(self):
        q,c=D(160),D(48000)
        basis=c/q*D(20)
        self.assertEqual((q-D(20),c-basis),(D(140),D(42000)))
        new_q,new_c=D(60),D(24000)
        self.assertEqual(new_c/new_q,D(400))
        self.assertEqual((c-basis)/(q-D(20)),D(300))
if __name__=="__main__":
    unittest.main()
