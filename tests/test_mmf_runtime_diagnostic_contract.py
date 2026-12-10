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
    def test_scoped_chain_diagnostics_and_final_success_are_unambiguous(self):
        chain = P.split("# Scoped full-history chain:", 1)[1]
        self.assertIn("if ($result -cmatch '^FAIL_[a-z]+_-?[0-9]+$') {", chain)
        self.assertIn("if ($result -cmatch '^FAIL_-?[0-9]+$') {", chain)
        self.assertEqual(chain.count("} finally {"), 1)
        self.assertEqual(chain.count("Write-Output 'MMF_EXCEL_SMOKE=PASS'"), 1)
        self.assertLess(chain.index("throw 'Scoped export regression failed'"), chain.index("$scopedOutput = [IO.Path]::GetFullPath($result)"))
        self.assertLess(chain.index("throw 'Scoped read-only verification failed'"), chain.index("Write-Output ('DELTA_SCOPED_' + $stepNo + '=PASS')"))
        self.assertLess(chain.index("Scoped original base hash changed"), chain.index("Write-Output 'MMF_EXCEL_SMOKE=PASS'"))
        self.assertIn("foreach ($stepNo in @(1, 2))", chain)
        self.assertIn("Scoped input hash changed", chain)
        self.assertIn("Scoped output hash changed", chain)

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
    def test_checkpoint_is_only_fixed_token_in_synthetic_workbook(self):
        helper = S.split("Private Sub MMFDeltaWriteCheckpoint()", 1)[1].split("End Sub", 1)[0]
        for guard in ('If Not mSmokeDiagnostic Then Exit Sub',
                      'ThisWorkbook.Name <> "smoke.xlsm"',
                      'ThisWorkbook.ReadOnly',
                      'Like "mmf-excel-*"',
                      'If Not fs.FileExists(tracePath) Then Exit Sub'):
            self.assertIn(guard, helper)
            self.assertLess(helper.index(guard), helper.index("Open tracePath For Append"))
        self.assertIn('Print #f, "MMF_DELTA_CHECKPOINT=" & mSmokeStage', helper)
        self.assertNotIn("Err.Description", helper)
        self.assertIn("If opened Then Close #f", helper)
        stages = [line for line in S.splitlines() if 'If mSmokeDiagnostic Then mSmokeStage = "' in line]
        self.assertGreaterEqual(len(stages), 30)
        for line in stages:
            self.assertIn(line + "\n" + line[:len(line)-len(line.lstrip())] + "If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint", S)

    def test_probe_and_com_checkpoint_failure_are_separate(self):
        self.assertIn('Public Function MMFDeltaProbe() As String', S)
        probe = P.index("MMF_DELTA_PROBE_BEFORE_SAVE=PASS")
        self.assertLess(probe, P.index("$book.Save()", probe))
        self.assertLess(P.index("SAVE_REOPEN=PASS"), P.index("MMF_DELTA_PROBE_AFTER_REOPEN=PASS"))
        self.assertLess(P.index("MMF_DELTA_PROBE_AFTER_REOPEN=PASS"), P.index("[IO.File]::WriteAllText($trace, '')"))
        self.assertIn("'^MMF_DELTA_CHECKPOINT=([a-z_]+)$'", P)
        self.assertIn("$ex = $ex.InnerException", P)
        self.assertLess(P.index("throw $failure"), P.index("DELTA_EXPORT=PASS"))

if __name__=="__main__":
    unittest.main()
