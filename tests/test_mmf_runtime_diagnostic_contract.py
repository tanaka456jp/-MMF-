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
    def test_diagnostic_survives_output_stream_filtering(self):
        marker = P.index("if ($staged -cmatch")
        assign = P.index("$stage = $staged", marker)
        emit = P.index("Write-Output $staged", marker)
        fail = P.index("throw 'Synthetic native import or delta export failed'", marker)
        self.assertLess(marker, assign)
        self.assertLess(assign, emit)
        self.assertLess(emit, fail)
        self.assertEqual(P.count("$stage = $staged"), 1)
        self.assertIn("'MMF Excel smoke failed at stage: ' + $stage + '; HRESULT: ' + $_.Exception.HResult", P)
        self.assertNotIn("$_.Exception.Message", P)

    def test_diagnostic_call_and_output_checks_have_distinct_stages(self):
        checkpoints = (
            (": invoke diagnostic macro", "$staged = [string]$excel.Run($exportMacro)"),
            (": classify return", "if ($staged -cmatch"),
            (": normalize output path", "$fullStaged = [IO.Path]::GetFullPath($staged)"),
            (": verify isolated path", "if (-not $fullStaged.StartsWith"),
            (": verify staged file", "if (-not (Test-Path -LiteralPath $fullStaged"),
            (": hash staged file", "$stageHash = (Get-FileHash"),
        )
        last = -1
        for label, action in checkpoints:
            stage = P.index("$stage = 'synthetic native import and delta export" + label + "'")
            pos = P.index(action, stage)
            self.assertLess(last, stage)
            self.assertLess(stage, pos)
            last = pos
        self.assertLess(P.index("Empty synthetic diagnostic return"), P.index("$fullStaged = [IO.Path]::GetFullPath($staged)"))
if __name__=="__main__":
    unittest.main()
