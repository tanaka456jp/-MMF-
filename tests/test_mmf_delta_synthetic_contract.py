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
    def test_fault_probes_precede_export(self):
        confirm = 'candidate.Range("W8").Value2 = "確認済"'
        probe = 'If MMFDeltaRollbackSelfTest() <> "PASS" Then Err.Raise'
        export = 'Call MMF銘柄_差分試算本体(True, 0, outputPath, True)'
        self.assertLess(E.index(confirm), E.index(probe))
        self.assertLess(E.index(probe), E.index(export))
        self.assertEqual(E.count(probe), 1)
    def test_independent_expected_balances(self):
        for token in ('gen.Range("V14").Value2, 48000#','spec.Range("V12").Value2, 18000#','out.Cells(last, "F").Value2, 300#','out.Cells(last, "G").Value2, 210#','out.Cells(last, "H").Value2, 66000#'):
            self.assertIn(token,R)
        self.assertIn("MMFDeltaReimportSelfTest()",R)
    def test_independent_moving_average_and_gain(self):
        from decimal import Decimal as D
        quantity = D(100) + D(100)
        cost = D(20000) + D(40000)
        sold = D(40)
        proceeds = D(24000)
        basis = cost / quantity * sold
        self.assertEqual(basis, D(12000))
        self.assertEqual(proceeds - basis, D(12000))
        self.assertEqual(cost - basis, D(48000))
        self.assertEqual((cost - basis) / (quantity - sold), D(300))
        self.assertNotEqual(basis, (cost + D(18000)) / (quantity + D(50)) * sold)
        for token in ('gen.Range("P14").Value2, 24000#', 'gen.Range("R14").Value2, 12000#', 'gen.Range("S14").Value2, 12000#', 'gen.Range("U14").Value2, 480#'):
            self.assertIn(token, R)
        self.assertEqual(E.count("Call MMF銘柄_合成売却前照合"), 2)
        self.assertIn("Call MMF銘柄_合成売却前照合", R)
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
