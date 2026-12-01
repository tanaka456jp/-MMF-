"""Mixed-currency synthetic chain: static source wiring and independent expected amounts."""
from pathlib import Path
from decimal import Decimal as D
import unittest
ROOT=Path(__file__).resolve().parents[1]
S=(ROOT/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P=(ROOT/"scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
E=S.split("Public Function MMFDeltaSyntheticMixedExportSelfTest()",1)[1].split("End Function",1)[0]
R=S.split("Public Function MMFDeltaSyntheticMixedReimportSelfTest(",1)[1].split("End Function",1)[0]
G=S.split("Private Sub MMF銘柄_混在合成隔離確認()",1)[1].split("End Sub",1)[0]
V=S.split("Private Sub MMF銘柄_混在合成期待値(",1)[1].split("End Sub",1)[0]
T=S.split("Private Function MMF銘柄_新規差分試算本体()",1)[1].split("End Function",1)[0]
class MixedChain(unittest.TestCase):
    def test_native_scoped_entrypoints_and_counts(self):
        for token in ("mCurrentYearPreview = True Else mNextYearPreview = True","Call MMF銘柄_差分候補","added <> 3 Or matched <> expectedMatches","result = MMF銘柄_新規差分試算本体()","MMF銘柄_差分既存照合() <> oldCount"):
            self.assertIn(token,E)
        self.assertIn("MMFDeltaReimportSelfTest()",R)
        self.assertIn("Not ThisWorkbook.ReadOnly",R)
        self.assertIn("Case 7:",R)
        self.assertIn("Case 10:",R)
    def test_guard_and_private_flags(self):
        for token in ("smoke-mixed-next.xlsm","smoke-mixed-current.xlsm","mmf-excel-*","ThisWorkbook.ReadOnly","Application.Workbooks.Count <> 1","marker.ProtectContents","SyntheticUSD|USD","SyntheticAUD|AUD"):
            self.assertIn(token,G)
        self.assertIn("If Not mSmokeMode Or Not mSmokeChain Then Err.Raise",T)
        self.assertIn("Call MMF銘柄_混在合成隔離確認",T)
        self.assertIn('mNewExportFolder = "": mNewExportPath = ""',E)
    def test_independent_expected_values(self):
        q,c=D(70),D(14000)
        basis=c/q*D(20)
        self.assertEqual(basis,D(4000))
        self.assertEqual(D(6000)-basis,D(2000))
        self.assertEqual((q-D(20),c-basis),(D(50),D(10000)))
        self.assertEqual(c-basis+D(9000),D(19000))
        self.assertEqual((c-basis)/(q-D(20)),D(200))
        for token in ('gen.Range("R13").Value2, 4000#','gen.Range("S13").Value2, 2000#','out.Cells(last, "H").Value2, 19000#','spec.Range("V12").Value2, 5000#','一般口座ゼロ時の取得単価は空欄'):
            self.assertIn(token,V)
    def test_powershell_preserves_all_files(self):
        for token in ("Name = 'next'; Count = 7","Name = 'current'; Count = 10","Mixed working copy hash changed","Mixed staged file hash changed","Previous mixed staged file hash changed","Mixed base file hash changed","MMFDeltaSyntheticMixedReimportSelfTest"):
            self.assertIn(token,P)
        self.assertLess(P.index("DELTA_YEAR_"),P.index("DELTA_MIXED_"))
        self.assertLess(P.index("DELTA_MIXED_"),P.index("MMF_EXCEL_SMOKE=PASS"))
    def test_mixed_diagnostic_fails_closed(self):
        d=S.split("Public Function MMFDeltaSyntheticMixedExportDiagnostic()",1)[1].split("End Function",1)[0]
        self.assertIn("path = MMFDeltaSyntheticMixedExportSelfTest()",d)
        self.assertIn("MMF_DELTA_FAILURE=",d)
        self.assertNotIn("Err.Description",d)
        self.assertIn("ModuleMMFSecurities.MMFDeltaSyntheticMixedExportDiagnostic",P)
        self.assertIn("MMF_MIXED_LAST_CHECKPOINT=",P)
        self.assertLess(P.index("throw 'Synthetic mixed export failed'"),P.index("[IO.Path]::GetFullPath($mixedStaged)"))
        self.assertIn("mixed_copy_delete_temp",S)
        self.assertIn("mixed_trial_restore",S)
if __name__=="__main__":
    unittest.main()
