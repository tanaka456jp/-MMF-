"""Reimport of a read-only staging copy: source contracts, not Excel execution."""
from pathlib import Path
import unittest
S = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
R = S.split("Public Function MMFDeltaReimportSelfTest()", 1)[1].split("End Function", 1)[0]
E = S.split("Private Sub MMF銘柄_差分複製出力(", 1)[1].split("End Sub", 1)[0]

class DeltaReimportContracts(unittest.TestCase):
    def test_read_only_isolated_copy(self):
        for token in ("Not ThisWorkbook.ReadOnly", "Application.Workbooks.Count <> 1", "MMF_反映試験_申告不可.xlsm", "marker.ProtectContents"):
            self.assertIn(token, R)
        self.assertNotIn("ThisWorkbook.Save", R)
        self.assertNotIn("AutomationSecurity = 1", R)

    def test_recalc_and_actual_preview(self):
        self.assertEqual(R.count("Application.CalculateFullRebuild"), 2)
        self.assertLess(R.index("Call MMF銘柄_差分保全記録"), R.index("Call MMF銘柄_差分候補"))
        self.assertLess(R.index("Call MMF銘柄_差分候補"), R.index("Call MMF銘柄_差分保全照合"))
        self.assertIn("Application.CalculationState <> xlDone", R)
        self.assertIn("MMF銘柄_差分まとめ行照合(gen, spec, ws)", R)
        self.assertIn("MMF銘柄_再取込計算エラー(v)", R)

    def test_no_missing_or_new_rows(self):
        self.assertIn('out.Range("Y2").Value2, 0#', R)
        self.assertIn("lastCandidate - 4 <> checked", R)
        self.assertIn('<> "取込確認表一致候補"', R)
        self.assertIn("If candidateOwned Then", R)

    def test_old_candidate_removed_only_from_copy(self):
        self.assertIn('Set target = copyBook.Worksheets("差分取込候補")', E)
        self.assertLess(E.index('Set target = copyBook.Worksheets("差分取込候補")'), E.index("copyBook.Save"))
        self.assertIn("候補の削除先が不正", E)

if __name__ == "__main__":
    unittest.main()
