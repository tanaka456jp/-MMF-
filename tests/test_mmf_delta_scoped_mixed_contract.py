"""Mixed scoped imports: source contracts and independent arithmetic, not Excel runtime."""
from pathlib import Path
from decimal import Decimal as D
from collections import Counter
import unittest
S=(Path(__file__).resolve().parents[1]/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
T=S.split("Private Function MMF銘柄_新規差分試算本体()",1)[1].split("End Function",1)[0]
G=S.split("Private Sub MMF銘柄_新規反映既存確認(",1)[1].split("End Sub",1)[0]
M=S.split("Private Sub MMF銘柄_混在既存試算(",1)[1].split("End Sub",1)[0]
P=S.split("Private Sub MMF銘柄_混在期間確認(",1)[1].split("End Sub",1)[0]
B=S.split("Private Function MMF銘柄_混在原本期首(",1)[1].split("End Function",1)[0]
class ScopedMixed(unittest.TestCase):
    def test_scope_and_count(self):
        self.assertIn("scopeYear = MMF銘柄_翌年範囲確認(candidate, cutoff, checked)",T)
        self.assertIn("MMF銘柄_混在期間確認(candidate, scopeYear)",T)
        self.assertIn("expectedMatches - MMF銘柄_年以前件数(review, scopeYear)",G)
        self.assertIn("matches <> expectedMatches",G)
        self.assertIn('candidate.Range("Y2").Value2, 0#',T)
        old=Counter([(2025,"a"),(2025,"b"),(2026,"c")])
        self.assertEqual(sum(v for (y,_),v in old.items() if y>=2026),1)
        self.assertEqual(sum(v for (y,_),v in old.items() if y>=2027),0)
    def test_reject_outside_year_and_unexpected_matches(self):
        self.assertIn("candidate.Cells(r, 28).Value2",P)
        self.assertIn("candidate.Cells(r, 5).Value2",P)
        self.assertEqual(P.count("<> scopeYear"),2)
        self.assertIn('mode = "翌年限定 v1" And',P)
    def test_opening_reference_not_ledger_reset(self):
        self.assertIn("MMF銘柄_年初数量(ws, scopeYear)",B)
        self.assertIn('ws.Range("B4").Value2',B)
        self.assertIn("openingQty = openingQty + MMF銘柄_混在原本期首(ws, scopeYear)",G)
        self.assertIn("openingQty = openingQty + MMF銘柄_混在原本期首(ws, scopeYear)",M)
        self.assertIn("cutoff, scopeYear, genRows, specRows, True",M)
        self.assertIn('opening = Array(ws.Range("B4").Value2, ws.Range("D4").Value2, ws.Range("F4").Value2)',M)
    def test_independent_prior_cost_and_new_security(self):
        q,c=D(160),D(48000)
        basis=c/q*D(20)
        q,c=q-D(20),c-basis
        self.assertEqual((q,c),(D(140),D(42000)))
        self.assertEqual((c+D(24000))/(q+D(60)),D(330))
        self.assertEqual(D(12000)/D(30),D(400))
        self.assertEqual(D(140)+D(50),D(190))
        self.assertNotEqual(D(210),D(190))
if __name__=="__main__":
    unittest.main()
