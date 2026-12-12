"""Safety contracts for Windows Excel smoke orchestration, not Excel runtime tests."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
WORKFLOW = (ROOT / ".github/workflows/mmf-excel-smoke.yml").read_text(encoding="utf-8")
READINESS = (ROOT / "scripts/Test-MmfExcelReadiness.ps1").read_text(encoding="utf-8")

class ExcelSmokeContracts(unittest.TestCase):
    def test_only_versioned_template_copy_is_opened(self):
        self.assertIn("param([switch]$FxOnly)", SCRIPT)
        self.assertNotIn("[string]$WorkbookPath", SCRIPT)
        self.assertIn("Copy-Item -LiteralPath $template -Destination $copy", SCRIPT)
        self.assertEqual(2, SCRIPT.count("Workbooks.Open($copy, 0, $false)"))
        self.assertNotIn("Workbooks.Open($template", SCRIPT)
        self.assertIn("Original template hash changed", SCRIPT)

    def test_compile_and_runtime_are_separate_gates(self):
        for marker in ("VBA_COMPILE=PASS", "TRANSFER_CHRONOLOGY=PASS",
                       "TRANSFER_XLSM_FIXTURE=PASS", "TRANSFER_XLSM_IMPORT=PASS",
                       "DOMESTIC_TAX_REFERENCE=PASS", "NORMAL_STARTUP_MENU=PASS", "SAVE_REOPEN=PASS", "MMF_EXCEL_SMOKE=PASS"):
            self.assertIn(marker, SCRIPT)
        self.assertIn("if ($compile.Enabled) { throw", SCRIPT)
        self.assertEqual(2, SCRIPT.count("$excel.Run($macro)"))

    def test_transfer_failure_diagnostic_is_bounded(self):
        code = (ROOT / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8-sig")
        probe = code.split("Public Function MMF移管_時系列自己試験()", 1)[1].split("End Function", 1)[0]
        for phase in ("arithmetic", "summary", "history", "append", "boundary", "save", "carry", "projection", "chain", "integratedsummary", "readback", "copyroute", "liquidation", "accountseparation", "reject"):
            self.assertIn(f'phase = "{phase}"', probe)
            self.assertIn(phase, SCRIPT.split("$transferResult -cmatch", 1)[1].splitlines()[0])
        self.assertIn('"FAIL|" & phase & "|" & CStr(Err.Number)', probe)
        self.assertNotIn("Err.Description", probe)
        self.assertIn("if ($transferResult -cne 'PASS')", SCRIPT)
        self.assertIn("throw 'Synthetic chronology self-test failed'", SCRIPT)
        self.assertEqual(1, SCRIPT.count("$transferResult -cmatch"))
        pattern = SCRIPT.split("$transferResult -cmatch", 1)[1].splitlines()[0]
        self.assertTrue(pattern.endswith("$\') {"))
        self.assertEqual(1, SCRIPT.count("MMF_EXCEL_SMOKE=PASS"))

    def test_script_edits_trigger_static_contracts(self):
        workflow = (ROOT / ".github/workflows/mmf-print.yml").read_text(encoding="utf-8")
        for path in ("scripts/Test-MmfExcel.ps1", "scripts/Test-MmfExcelReadiness.ps1", ".github/workflows/mmf-excel-smoke.yml"):
            self.assertEqual(2, workflow.count(f"\'{path}\'"))

    def test_no_untrusted_pr_trigger_or_generic_runner(self):
        self.assertNotIn("pull_request", WORKFLOW)
        self.assertIn("runs-on: [self-hosted, Windows, mmf-excel]", WORKFLOW)
        self.assertIn("github.ref == 'refs/heads/fix/mmf-summary-validation-20261130'", WORKFLOW)
        self.assertIn("persist-credentials: false", WORKFLOW)

    def test_dedicated_job_allows_the_full_serial_persistence_suite(self):
        self.assertIn("timeout-minutes: 30", WORKFLOW)
        self.assertIn("cancel-in-progress: false", WORKFLOW)
        for suite in ("DELTA_YEAR_", "DELTA_MIXED_"):
            start = f"('{suite}' + $step.Name.ToUpperInvariant() + '=START')"
            passed = f"('{suite}' + $step.Name.ToUpperInvariant() + '=PASS')"
            self.assertLess(SCRIPT.index(start), SCRIPT.index(passed))

    def test_public_fx_is_independent_and_preserves_safety(self):
        self.assertIn("if ($FxOnly) {", SCRIPT)
        self.assertIn("Test-MmfExcel.ps1 -FxOnly", WORKFLOW)
        fx_job = WORKFLOW.split("  excel-fx:", 1)[1].split("  excel-smoke:", 1)[0]
        smoke_job = WORKFLOW.split("  excel-smoke:", 1)[1]
        self.assertIn("needs: runner-gate", fx_job)
        self.assertIn("timeout-minutes: 12", fx_job)
        self.assertIn("Test-MmfPrivateLedger.ps1 -Synthetic", fx_job)
        self.assertLess(fx_job.index("Test-MmfExcelReadiness.ps1"), fx_job.index("Test-MmfExcel.ps1 -FxOnly"))
        self.assertIn("needs: [runner-gate, excel-fx]", smoke_job)
        self.assertIn("always() && !cancelled() && needs.runner-gate.result == 'success'", smoke_job)
        self.assertNotIn(" -FxOnly", smoke_job)
        self.assertIn("runs-on: [self-hosted, Windows, mmf-excel]", fx_job)
        compiled = SCRIPT.index("VBA_COMPILE=PASS")
        self.assertLess(compiled, SCRIPT.index("if ($FxOnly) {", compiled))
        self.assertLess(SCRIPT.index("FX initial working copy hash differs from template"),
                        SCRIPT.index("Workbooks.Open($copy, 0, $false)"))
        self.assertIn("if ((Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash -ne $hash)", SCRIPT)
        self.assertNotIn("if ((Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash -ne $compiledHash)", SCRIPT)
        self.assertLess(SCRIPT.index("AUTO_FX_PUBLIC_REFERENCE=PASS"), SCRIPT.index("synthetic transfer chronology"))
        self.assertIn("FX invoke annual acquisition VBA", SCRIPT)
        self.assertIn("Compiled synthetic base hash changed", SCRIPT)
        self.assertIn("ModuleMMFFX.MMFAutoFXPublicSelfTest", SCRIPT)
        self.assertIn("FX initial working copy hash differs from template", SCRIPT)
        self.assertIn("FX test workbook path differs from working copy", SCRIPT)
        code = (ROOT / "source/standard/ModuleMMFFX.bas").read_text(encoding="utf-8")
        native = code.split("Public Function MMFAutoFXPublicSelfTest()", 1)[1].split("End Function", 1)[0]
        for guard in ('ThisWorkbook.ReadOnly', 'ThisWorkbook.Name <> "smoke.xlsm"',
                      'Like "mmf-excel-*"', 'Application.Workbooks.Count <> 1',
                      'Application.AutomationSecurity <> 3', 'Application.EnableEvents'):
            self.assertLess(native.index(guard), native.index("fx.UsedRange.ClearContents"))
        self.assertEqual(native.count("Call MMF為替_必要年取得(review)"), 4)
        self.assertEqual(native.count("Abs(CDbl(actual) - CDbl(expected(i)))"), 3)
        self.assertEqual(native.count("Abs(CDbl(actual) - CDbl(annualRates(i)))"), 2)
        self.assertLess(native.index('stage = "annual_compare"'), native.index('stage = "annual_cache_reuse"'))
        self.assertIn("Array(157.56, 155.56, 156.56, 106.82, 102.82, 104.82)", native)
        self.assertIn("If fx.Cells(fx.Rows.Count, 1).End(xlUp).Row <> lastRow Then GoTo Failed", native)
        self.assertNotIn("ThisWorkbook.Save", native)

    def test_readiness_checks_before_smoke(self):
        self.assertLess(WORKFLOW.index("Test-MmfExcelReadiness.ps1"), WORKFLOW.index("Test-MmfExcel.ps1"))
        for marker in ("WINDOWS_INTERACTIVE=PASS", "EXCEL_BLANK_WORKBOOK=PASS",
                       "VBPROJECT_ACCESS=PASS", "VBE_COMPILE_COMMAND=AVAILABLE",
                       "MMF_EXCEL_PREFLIGHT=BLOCKED", "MMF_EXCEL_PREFLIGHT=PASS"):
            self.assertIn(marker, READINESS)
        self.assertIn("$session -eq 0", READINESS)
        self.assertIn("$excel.AutomationSecurity = 3", READINESS)
        self.assertIn("$book.Close($false)", READINESS)
        self.assertNotIn("Workbooks.Open", READINESS)
        self.assertNotIn("Set-ItemProperty", READINESS)
        self.assertNotIn("MMF_EXCEL_SMOKE=PASS", READINESS)

    def test_missing_opt_in_is_failure_not_runtime_pass(self):
        self.assertIn("vars.MMF_EXCEL_RUNNER_ENABLED", WORKFLOW)
        self.assertIn("Excel runtime NOT RUN", WORKFLOW)
        self.assertIn("exit 1", WORKFLOW)
        self.assertIn("needs: runner-gate", WORKFLOW)
        self.assertIn("Excel runtime: BLOCKED (not executed)", WORKFLOW)

if __name__ == "__main__":
    unittest.main()
