"""Temporary summary regeneration contracts; Excel runtime is a separate gate."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1] / "source/standard"
A = (ROOT / "ModuleMMFAccounts.bas").read_text(encoding="utf-8")
S = (ROOT / "ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P = S.split("Private Function MMF銘柄_差分まとめ検証(",1)[1].split("End Function",1)[0]
V = S.split("Private Sub MMF銘柄_差分まとめ行照合(",1)[1].split("End Sub",1)[0]
T = S.split("Private Sub MMF銘柄_差分試算本体(",1)[1].split("End Sub",1)[0]

class DeltaSummaryContracts(unittest.TestCase):
    def test_explicit_isolated_targets(self):
        for token in ('trialGen.Name Like "MMF_TMP_G####"', 'trialSpec.Name Like "MMF_TMP_S####"', 'trialOut.Name Like "MMF_TMP_M####"', 'If Not trialMode Then Call MMF口座_まとめ未更新'):
            self.assertIn(token,A)
        self.assertIn("MMF口座_まとめ更新(True, Nothing, gen, spec, out)",P)
        self.assertIn("created.Add out",P)
        self.assertIn("originalOut.Range(addr).Formula",P)
        self.assertNotIn("originalOut.Range(addr).Formula =",P)

    def test_all_modes_before_cleanup(self):
        self.assertIn('Array("年次", "月次", "明細")',P)
        self.assertIn('out.Range("K5").Value2 = oldMode',P)
        self.assertIn("rebuiltLedgers.Add k, trial",T)
        self.assertLess(T.index("summaryCount = MMF銘柄_差分まとめ検証"),T.index("trial.Delete"))
        self.assertLess(T.index("summaryCount = MMF銘柄_差分まとめ検証"),T.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"))

    def test_row_checks_use_general_only_and_combined_totals(self):
        self.assertIn("cost(1) / qty(1)",V)
        self.assertIn("If qty(1) = 0#",V)
        self.assertIn('out.Cells(r, "G").Value2, qty(1) + qty(2)',V)
        self.assertIn('out.Cells(r, "H").Value2, cost(1) + cost(2)',V)
        self.assertIn("nextRow(1) <= lastRow(1) Or nextRow(2) <= lastRow(2)",V)
        self.assertIn("MMF銘柄_台帳入力次行(ws, nextRow(chosen) + 1, lastRow(chosen))",V)
        self.assertIn("If dates(2) < dates(1) Then chosen = 2",V)
        self.assertIn("If firstDay <> dayStart Or lastDay <> dayEnd",V)

    def test_independent_expected_values(self):
        def values(gq,gc,sq,sc):
            return (gc/gq if gq else None,gq+sq,gc+sc)
        self.assertEqual(values(100,150,200,1000),(1.5,300,1150))
        self.assertEqual(values(100,150,300,2000),(1.5,400,2150))
        self.assertEqual(values(0,0,300,2000),(None,300,2000))

if __name__ == "__main__":
    unittest.main()
