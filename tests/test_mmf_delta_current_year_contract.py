"""Current-year cumulative import and scoped reimport, source contracts only."""
from collections import Counter
from pathlib import Path
import unittest
S = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P = S.split("Public Sub MMF銘柄_差分候補()",1)[1].split("End Sub",1)[0]
T = S.split("Private Sub MMF銘柄_差分試算本体(",1)[1].split("End Sub",1)[0]
R = S.split("Public Function MMFDeltaReimportSelfTest()",1)[1].split("End Function",1)[0]
B = S.split("Private Function MMF銘柄_年初数量(",1)[1].split("End Function",1)[0]
V = S.split("Private Sub MMF銘柄_年内再取込残高(",1)[1].split("End Sub",1)[0]
class CurrentYearContracts(unittest.TestCase):
    def test_scoped_multiset_preserves_prior_year_but_not_missing_in_year(self):
        old = Counter([(2025,"a"),(2025,"b"),(2026,"c"),(2026,"c")])
        excluded = sum(n for (year,_),n in old.items() if year < 2026)
        same = Counter([(2026,"c"),(2026,"c")])
        self.assertEqual(sum((old-same).values())-excluded,0)
        self.assertEqual(sum((old-Counter([(2026,"c")])).values())-excluded,1)
        updated = same + Counter([(2026,"d")])
        self.assertEqual(sum((updated-old).values()),1)
        self.assertIn("countMissing = countMissing - excluded",P)
        self.assertIn("excluded = MMF銘柄_年以前件数(review, scopeYear)",P)
    def test_year_opening_from_prior_rows_not_current_close(self):
        self.assertIn('ws.Range("B4").Value2',B)
        self.assertIn(">= firstDay Then Exit For",B)
        self.assertIn("MMF銘柄_差分試算残高(ws, r)",B)
        self.assertIn('openingTotals(code) = MMF銘柄_年初数量(ledgers',T)
        self.assertIn('If CStr(candidate.Range("AG1").Value2) = "翌年限定 v1" And status',T)
    def test_scope_reimport_matches_and_checks_balance_without_save(self):
        self.assertIn("expectedRows = checked - MMF銘柄_年以前件数(review, scopeYear)",R)
        self.assertIn("lastCandidate - 4 <> expectedRows",R)
        self.assertIn("MMF銘柄_年内再取込残高(ix, out, scopeYear)",R)
        self.assertIn('out.Range("Y2").Value2, 0#',R)
        self.assertIn('MMF銘柄_差分証跡読込(candidate, names, currencies, openingTotals)',V)
        self.assertIn("CDbl(item(0)) < CDbl(dates(k))",V)
        self.assertIn("Abs(CDbl(item(1)) - CDbl(closing(k)))",V)
        self.assertNotIn("ThisWorkbook.Save",R)
    def test_explicit_modes_and_scope_protection(self):
        self.assertIn("年内限定 v1",P)
        self.assertIn("Year(CDate(dayNo)) <> scopeYear",P)
        self.assertIn("MMF銘柄_年内差分候補",S)
        self.assertIn("MMF銘柄_年内再取込試験",S)
        self.assertIn("mCurrentYearPreview = False",S)
if __name__ == "__main__":
    unittest.main()
