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
    def test_scoped_mixed_registration_shares_history_and_reserves_sheet_names(self):
        scoped=S.split("Private Function MMF銘柄_限定追加試算(",1)[1].split("End Function",1)[0]
        self.assertIn("n = 0\n    For Each key In newProof.Keys",scoped)
        self.assertIn("newTradeCount <> CLng(proof(3))",scoped)
        self.assertIn("MMF銘柄_限定複製履歴(review, history, trades, allPicked",scoped)
        self.assertIn("MMF銘柄_差分まとめ検証(ix, ledgers, appended, created, newProof.Count)",scoped)
        self.assertIn("MMF銘柄_差分反映計画(ix, review, ledgers, appended, newProof.Count)",scoped)
        self.assertIn("existingPlan.Remove review.Name",scoped)
        self.assertLess(scoped.index("Call MMF銘柄_新規反映複製("),scoped.index("Call MMF為替_限定保全復元"))
        scope=S.split("Private Function MMF銘柄_限定複製範囲(",1)[1].split("End Function",1)[0]
        self.assertIn("ElseIf newProof.Exists(code) Then",scope)
        self.assertIn("newCount <> newProof.Count",scope)
        self.assertIn("CDbl(item(5)) <> 0#",scope)
        export=S.split("Private Sub MMF銘柄_新規反映複製(",1)[1].split("End Sub",1)[0]
        self.assertIn("If scoped Is Nothing Then",export)
        self.assertIn('marker.Range("A3").Value2 = "限定取込期間延長 v1"',export)
        self.assertLess(export.index("保存後の限定範囲証跡が不正です"),export.index("fs.MoveFile partialPath, finalPath"))
        self.assertIn("scoped.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1",export)
    def test_scoped_chain_requires_protected_marker_and_increasing_period(self):
        guard=S.split("Private Sub MMF銘柄_限定連続条件(",1)[1].split("End Sub",1)[0]
        for token in ('marker.ProtectContents','限定取込期間延長 v1','ThisWorkbook.ReadOnly','ThisWorkbook.ProtectStructure','MMF_反映試験_申告不可.xlsm','差分取込候補','Application.Workbooks.Count <> 1','MMF_TMP_*','MMF_TMP_Q0001','<= oldEnd'):
            self.assertIn(token,guard)
        baseline=S.split("Private Sub MMF銘柄_限定連続台帳確認(",1)[1].split("End Sub",1)[0]
        self.assertLess(baseline.index("Application.CalculateFullRebuild"),baseline.index("MMF銘柄_差分既存照合()"))
        for token in ("MMF銘柄_差分まとめ行照合","MMF銘柄_再取込計算エラー","scopeWs.Cells(sr, 7).Value2"):
            self.assertIn(token,baseline)
        flow=S.split("Private Sub MMF銘柄_限定追加比較本体(",1)[1].split("End Sub",1)[0]
        self.assertIn("If calculateTrial And sourceEnd <= endDay Then",flow)
        self.assertLess(flow.index("Call MMF銘柄_限定連続条件(chainMarker)"),flow.index("Application.GetOpenFilename"))
        self.assertLess(flow.index("Call MMF銘柄_限定連続台帳確認"),flow.index("Set history = MMF銘柄_限定履歴候補"))
        for proc in ("MMF銘柄_差分複製出力","MMF銘柄_新規反映複製"):
            export=S.split("Private Sub "+proc+"(",1)[1].split("End Sub",1)[0]
            self.assertIn("Call MMF銘柄_限定連続条件(marker, scoped)",export)
            self.assertLess(export.index("Call MMF銘柄_限定連続条件(marker, scoped)"),export.index("ThisWorkbook.SaveCopyAs partialPath"))
            self.assertIn("If Not mSmokeMode Or Not mSmokeChain Then Err.Raise",export)
            self.assertIn("fs.FileExists(finalPath)",export)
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
