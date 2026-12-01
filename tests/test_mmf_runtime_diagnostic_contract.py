"""Safe synthetic runtime failure diagnostics; no Windows runtime claim."""
from pathlib import Path
import unittest
ROOT=Path(__file__).resolve().parents[1]
S=(ROOT/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P=(ROOT/"scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
D=S.split("Public Function MMFDeltaSyntheticExportDiagnostic()",1)[1].split("End Function",1)[0]
E=S.split("Public Function MMFDeltaSyntheticExportSelfTest()",1)[1].split("End Function",1)[0]
class RuntimeDiagnostic(unittest.TestCase):
    def test_existing_real_path_retained(self):
        self.assertIn("path = MMFDeltaSyntheticExportSelfTest()",D)
        for token in ("native_import","confirmed_calculation","initial_history_check","rollback","delta_export","export_readback"):
            self.assertIn('mSmokeStage = "'+token+'"',E)
    def test_sanitized_error_marker(self):
        self.assertIn("mSmokeOriginalError = Err.Number",S)
        self.assertIn('"; ORIGINAL_ERROR=" & CStr(original)',D)
        line=next(x for x in D.splitlines() if 'MMF_DELTA_FAILURE=' in x)
        self.assertNotIn("description",line)
        self.assertNotIn("path",line)
        self.assertEqual(D.count('mSmokeDiagnostic = False: mSmokeStage = "": mSmokeOriginalError = 0'),2)
    def test_failed_marker_not_path_or_pass(self):
        self.assertIn("ModuleMMFSecurities.MMFDeltaSyntheticExportDiagnostic",P)
        self.assertIn("Write-Output $staged",P)
        self.assertEqual(P.count("Write-Output 'MMF_EXCEL_SMOKE=PASS'"),1)
        self.assertIn("REASON=[a-z_]+$') {",P)
        self.assertLess(P.index("throw 'Synthetic native import or delta export failed'"),P.index("$fullStaged = [IO.Path]::GetFullPath($staged)"))
        self.assertLess(P.index("Malformed synthetic diagnostic marker"),P.index("DELTA_EXPORT=PASS"))
if __name__=="__main__":
    unittest.main()
