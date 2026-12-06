"""New-security zero-opening isolated trial; source contracts only."""
from pathlib import Path
from decimal import Decimal as D
import unittest
S=(Path(__file__).resolve().parents[1]/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P=S.split("Public Sub MMF銘柄_差分候補()",1)[1].split("End Sub",1)[0]
T=S.split("Private Function MMF銘柄_新規差分試算本体()",1)[1].split("End Function",1)[0]
class NewSecurity(unittest.TestCase):
    def test_explicit_zero_identity(self):
        self.assertIn('MMF銘柄_新規識別(ix, code, label, ccy)',P)
        self.assertIn('expected <> 0# Or Not MMF銘柄_新規原本ゼロ',P)
        self.assertIn('銘柄識別要確認',S)
        self.assertIn('candidate.Cells(r, 32).Value2, 0#',T)
        self.assertIn('If MMF銘柄_文字(v) <> "" Then MMF銘柄_新規原本ゼロ',S)
    def test_trial_and_all_summary_modes(self):
        for token in ('opening = Array(0#, 0#, 0#)','MMF_TMP_G','MMF_TMP_S','Array("年次", "月次", "明細")','MMF銘柄_差分まとめ行照合(gen, spec, out)','CDbl(genState(0)) + CDbl(specState(0)), CDbl(v(3))'):
            self.assertIn(token,T)
        self.assertIn('期首ゼロの口座で売付超過',S)
    def test_no_registration_or_save(self):
        self.assertIn('MMF銘柄_差分既存照合()',T)
        self.assertIn('MMF銘柄_差分保全記録(ws, contents, cellsTotal)',T)
        self.assertLess(T.index('MMF銘柄_差分保全照合(roster, contents)'),T.index('report.Name = "新規銘柄試算"'))
        self.assertNotIn('ThisWorkbook.Save',T)
        self.assertNotIn('review.Unprotect',T)
    def test_independent_account_balance(self):
        q,c=D(100),D(20000)
        basis=c/q*D(40)
        self.assertEqual(basis,D(8000))
        self.assertEqual((q-D(40),c-basis),(D(60),D(12000)))
        self.assertEqual((c-basis)/(q-D(40)),D(200))
        self.assertEqual(c-basis+D(18000),D(30000))
if __name__=="__main__":
    unittest.main()
