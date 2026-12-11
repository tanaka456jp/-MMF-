from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = (ROOT / "scripts/Test-MmfPrivateLedger.ps1").read_text(encoding="utf-8-sig")

class PrivateAcceptanceContracts(unittest.TestCase):
    def test_local_only_and_no_persistence(self):
        self.assertIn("$env:GITHUB_ACTIONS -eq 'true'", SCRIPT)
        self.assertIn("Keep the original outside the repository", SCRIPT)
        self.assertIn("$book.Close($false)", SCRIPT)
        self.assertIn("Original ledger hash changed", SCRIPT)
        self.assertNotIn("SaveAs(", SCRIPT)
        self.assertNotIn("Write-Output $sourcePath", SCRIPT)
        self.assertIn("MMF_PRIVATE_COST_CALCULATION=NOT_RUN", SCRIPT)

    def test_ci_uses_only_a_generated_fixture(self):
        workflow = (ROOT / ".github/workflows/mmf-excel-smoke.yml").read_text(encoding="utf-8")
        self.assertIn("ParameterSetName='Private'", SCRIPT)
        self.assertIn("ParameterSetName='Synthetic'", SCRIPT)
        self.assertIn("if (-not $Synthetic -and ($env:GITHUB_ACTIONS", SCRIPT)
        self.assertIn("synthetic-private.xlsx", SCRIPT)
        self.assertIn("MMF_SYNTHETIC_PRIVATE_IMPORT_FX=PASS", SCRIPT)
        self.assertIn("Test-MmfPrivateLedger.ps1 -Synthetic", workflow)
        self.assertNotIn("Test-MmfPrivateLedger.ps1 -LedgerPath", workflow)
        self.assertIn("countRaw <> 4 Or refs.Count <> 4", SCRIPT)
        for value in ("159.18", "100.5", "155.56", "102.82"):
            self.assertIn(value, SCRIPT)

    def test_import_and_actual_rate_checks(self):
        self.assertIn("Call MMF銘柄_取込実行(False)", SCRIPT)
        self.assertIn("If seen.Exists(k) Then GoTo Failed", SCRIPT)
        self.assertIn("If countRaw <> last - 4 Then GoTo Failed", SCRIPT)
        self.assertIn("Call MMF為替_必要年取得(review)", SCRIPT)
        self.assertIn("If CDbl(rate) <= 0# Then GoTo Failed", SCRIPT)
        self.assertIn("If Not IsEmpty(opening.Cells(r, c).Value2) Then GoTo Failed", SCRIPT)
        private = SCRIPT.split("Public Function MMFLocalPrivateAcceptance(", 1)[1].split("End Function", 1)[0]
        self.assertNotIn("Call MMF銘柄_取込実行(True)", private)

    def test_cost_calculation_is_synthetic_only_and_checks_nonzero_openings(self):
        block = SCRIPT.split("Public Function MMFLocalSyntheticCostAcceptance(", 1)[1].split("End Function", 1)[0]
        self.assertIn("If Not synthetic Then GoTo Failed", block)
        self.assertIn('fs.BuildPath(ThisWorkbook.Path, "synthetic-private.xlsx")', block)
        self.assertIn("Array(10#, 10#, 1000#,", block)
        self.assertIn("Array(20#, 20#, 2000#,", block)
        self.assertIn("Call MMF銘柄_取込実行(True)", block)
        self.assertIn("expectedCost = 1000# + 100# * expectedBuyRate", block)
        self.assertIn('spec.Range("R12").Value2, 1000#', block)
        self.assertIn('summary.Cells(last, "F").Value2, expectedCost / 110#', block)
        self.assertIn('summary.Cells(last, "G").Value2, 120#', block)
        self.assertIn("MMF_SYNTHETIC_PRIVATE_COST=PASS", SCRIPT)
        call = SCRIPT.split("$costResult = [string]$excel.Run(", 1)[0]
        self.assertTrue(call.rstrip().endswith("$stage = 'synthetic private-shaped cost acceptance'"))
        self.assertIn("if ($Synthetic) {", call.rsplit("throw 'Private acceptance not passed'", 1)[1])
        self.assertEqual(1, SCRIPT.count("Call MMF銘柄_取込実行(True)"))

    def test_all_security_private_schema_separate_from_full_import(self):
        for token in ("MMFLocalAllSecurityAcceptance", "MMFLocalAllSecurityFixture",
                      "MMF_SYNTHETIC_ALL_SECURITY_PRIVATE_SCHEMA=PASS",
                      "MMF_PRIVATE_ALL_SECURITY_SCHEMA=PASS", "MMF_PRIVATE_IMPORT_FX=NOT_RUN",
                      "supportedRows <> trades.Count", "seen.Count <> expected.Count",
                      "Call MMF銘柄_対象絞込(trades, openings, selected",
                      "Synthetic all-security source changed"):
            self.assertIn(token, SCRIPT)
        block = SCRIPT[SCRIPT.index("Public Function MMFLocalAllSecurityAcceptance"):SCRIPT.index("Public Function MMFLocalAllSecurityFixture")]
        self.assertNotIn("Call MMF銘柄_取込実行", block)
        self.assertNotIn("SaveAs", block)
        self.assertIn("Call MMF原本_保護ビューを閉じる(pv)", block)

    def test_synthetic_steps_run_after_external_fx_failure_but_candidate_requires_success(self):
        workflow = (ROOT / ".github/workflows/mmf-excel-smoke.yml").read_text(encoding="utf-8")
        step = workflow.split("Verify private acceptance harness using generated fixture only", 1)[1].split("  excel-smoke:", 1)[0]
        self.assertIn("if: always() && !cancelled() && steps.fx_readiness.outcome == 'success'", step)
        candidate = workflow.split("  candidate-build:", 1)[1].split("  updater-acceptance:", 1)[0]
        self.assertIn("needs: [runner-gate, excel-fx, excel-smoke]", candidate)
        self.assertIn("if: success()", candidate)
