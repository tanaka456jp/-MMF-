"""Synthetic native import/export/reimport wiring; Windows execution is a separate gate."""
from pathlib import Path
import unittest
ROOT = Path(__file__).resolve().parents[1]
S = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
E = S.split("Public Function MMFDeltaSyntheticExportSelfTest()",1)[1].split("End Function",1)[0]
R = S.split("Public Function MMFDeltaSyntheticReimportSelfTest()",1)[1].split("End Function",1)[0]
class SyntheticDeltaContracts(unittest.TestCase):
    def test_fixture_and_actual_production_paths(self):
        for token in ("synthetic-initial.xlsx", "synthetic-updated.xlsx", "MMF銘柄_取込実行(False)", "MMF銘柄_取込実行(True)", "Call MMF銘柄_差分候補", "MMF銘柄_差分試算本体(True, 0, outputPath, True)"):
            self.assertIn(token,E)
        self.assertIn("既存の取込データを変更しません",E)
    def test_independent_expected_balances(self):
        for token in ('gen.Range("V13").Value2, 12000#','spec.Range("V12").Value2, 18000#','out.Cells(last, "F").Value2, 200#','out.Cells(last, "G").Value2, 110#','out.Cells(last, "H").Value2, 30000#'):
            self.assertIn(token,R)
        self.assertIn("MMFDeltaReimportSelfTest()",R)
    def test_runner_reopens_read_only_and_verifies_disk_hash(self):
        self.assertIn("Workbooks.Open($fullStaged, 0, $true)",P)
        self.assertIn("Staged file hash changed",P)
        self.assertIn("Staged file outside isolated directory",P)
        self.assertLess(P.index("DELTA_EXPORT=PASS"),P.index("DELTA_REIMPORT=PASS"))
        self.assertLess(P.index("DELTA_REIMPORT=PASS"),P.index("MMF_EXCEL_SMOKE=PASS"))
    def test_test_state_cleared(self):
        for body in (E,R):
            self.assertEqual(body.count('mSmokeMode = False: mSmokeSource = ""'),2)
if __name__ == "__main__":
    unittest.main()
