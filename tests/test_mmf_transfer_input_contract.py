"""Transfer input adapter and independent chronology, not a Windows Excel run."""
from pathlib import Path
from decimal import Decimal as D
import unittest
ROOT=Path(__file__).resolve().parents[1]
S=(ROOT/"source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")
I=(ROOT/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P=S.split("Public Sub MMF移管_時系列入力作成()",1)[1].split("End Sub",1)[0]
T=S.split("Public Sub MMF移管_時系列入力試算()",1)[1].split("End Sub",1)[0]
E=S.split("Private Function MMF移管_入力イベント(",1)[1].split("End Function",1)[0]
B=S.split("Private Function MMF移管_時系列基準(",1)[1].split("End Function",1)[0]
class TransferAdapter(unittest.TestCase):
    def test_baseline_and_registered_history(self):
        self.assertIn("MMF銘柄_移管開始照合",B)
        self.assertIn("MMF銘柄_無取引基準日(spec)",B)
        self.assertIn("MMF銘柄_無取引基準日(gen)",B)
        self.assertIn("開始残高が変化しました",T)
        self.assertIn("day <= baseline",E)
    def test_protected_input_and_explicit_scope(self):
        self.assertIn(".Cells.Locked = True",P)
        self.assertIn('.Range("A11:I510").Locked = False',P)
        self.assertIn("HasFormula",E)
        self.assertIn('acct <> "特定口座"',E)
        self.assertIn("同一移管の重複候補",E)
        self.assertIn("同一名義・同一金融機関",T)
        self.assertIn("Optional ByVal requireTransfer As Boolean = True",E)
        self.assertIn("If requireTransfer And Not hasTransfer Then",E)
        self.assertIn("MMF移管_入力イベント(inputWs, baseline)",T)
        self.assertIn("MMF移管_入力イベント(src, baseline)",S)
    def test_registered_buttons_and_no_posting(self):
        self.assertIn('"MMF移管_時系列入力作成"',I)
        self.assertIn('"MMF移管_時系列入力試算"',I)
        self.assertIn("Set result = MMF移管_時系列試算(s, g, ev, ccy)",T)
        self.assertIn("data(i, 11) = rec(8)",T)
        self.assertIn("data(i, 13) = rec(7)",T)
        self.assertNotIn("ThisWorkbook.Save",T)
        self.assertIn("既存試算結果を上書きしません",T)
    def test_independent_partial_move_then_sale(self):
        s=(D(50),D(150),D(18000))
        g=(D(160),D(480),D(48000))
        moved=(D(20),D(60),D(7200))
        a=tuple(x-y for x,y in zip(s,moved))
        b=tuple(x+y for x,y in zip(g,moved))
        self.assertEqual(tuple(x+y for x,y in zip(a,b)),tuple(x+y for x,y in zip(s,g)))
        basis=b[2]*D(30)/b[0]
        self.assertEqual(basis,D(9200))
        self.assertEqual(D(12000)-basis,D(2800))
        self.assertEqual(a[2],D(10800))
        self.assertEqual(b[2]-basis,D(46000))
if __name__=="__main__":
    unittest.main()
