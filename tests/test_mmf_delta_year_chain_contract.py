"""Multi-year native import chain: independent values and orchestration contracts."""
from pathlib import Path
from decimal import Decimal as D
import unittest
ROOT=Path(__file__).resolve().parents[1]
S=(ROOT/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P=(ROOT/"scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
E=S.split("Public Function MMFDeltaSyntheticYearExportSelfTest()",1)[1].split("End Function",1)[0]
R=S.split("Public Function MMFDeltaSyntheticYearReimportSelfTest(",1)[1].split("End Function",1)[0]
G=S.split("Private Sub MMF銘柄_合成連続隔離確認()",1)[1].split("End Sub",1)[0]
X=S.split("Private Sub MMF銘柄_差分複製出力(",1)[1].split("End Sub",1)[0]
V=S.split("Private Sub MMF銘柄_合成連続期待値(",1)[1].split("End Sub",1)[0]
class YearChain(unittest.TestCase):
    def test_independent_moving_average(self):
        q,c=D(160),D(48000)
        sold=D(20)
        basis=c/q*sold
        self.assertEqual(basis,D(6000))
        self.assertEqual(D(10000)-basis,D(4000))
        q,c=q-sold,c-basis
        self.assertEqual((q+D(50),c+D(18000)),(D(190),D(60000)))
        q,c=q+D(60),c+D(24000)
        self.assertEqual(c/q,D(330))
        self.assertEqual((q+D(50),c+D(18000)),(D(250),D(84000)))
        for token in ('gen.Range("R15").Value2, 6000#','gen.Range("S15").Value2, 4000#','out.Cells(last, "F").Value2, 330#','out.Cells(last, "H").Value2, 84000#'):
            self.assertIn(token,V)
    def test_only_synthetic_chain_can_reexport_marked_workbook(self):
        self.assertIn("If Not mSmokeMode Or Not mSmokeChain Then Err.Raise",X)
        self.assertIn("Call MMF銘柄_合成連続隔離確認",X)
        for token in ("smoke-next.xlsm","smoke-current.xlsm","ThisWorkbook.ReadOnly","Application.Workbooks.Count <> 1","marker.ProtectContents","mmf-excel-*"):
            self.assertIn(token,G)
        self.assertIn("If Not (marker.Parent Is copyBook)",X)
    def test_actual_scoped_preview_rollback_export_and_reimport(self):
        for token in ("mNextYearPreview = True","mCurrentYearPreview = True","Call MMF銘柄_差分候補","MMFDeltaRollbackSelfTest()","MMF銘柄_差分試算本体(True, 0, outputPath, True)",'candidate.Range("AG3").Value2, 4#',"取込確認表一致候補"):
            self.assertIn(token,E)
        self.assertLess(E.index("MMFDeltaRollbackSelfTest()"),E.index("MMF銘柄_差分試算本体(True"))
        self.assertIn("result = MMFDeltaReimportSelfTest()",R)
        self.assertIn("MMF銘柄_合成連続期待値(expectedCount)",R)
        self.assertIn("Not ThisWorkbook.ReadOnly",R)
    def test_orchestrator_preserves_every_file(self):
        for token in ("Name = 'next'; Count = 5","Name = 'current'; Count = 6","Copy-Item -LiteralPath $previousStaged -Destination $yearCopy","Year working copy hash changed","Year staged file hash changed","Previous staged file hash changed","MMFDeltaSyntheticYearReimportSelfTest"):
            self.assertIn(token,P)
        self.assertLess(P.index("DELTA_REIMPORT=PASS"),P.index("DELTA_YEAR_"))
        self.assertLess(P.index("DELTA_YEAR_"),P.index("MMF_EXCEL_SMOKE=PASS"))
        self.assertNotIn("$book.Save()",P.split("foreach ($step",1)[1])
if __name__=="__main__":
    unittest.main()
