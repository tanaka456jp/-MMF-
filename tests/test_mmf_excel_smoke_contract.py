"""Safety contracts for Windows Excel smoke orchestration, not Excel runtime tests."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
WORKFLOW = (ROOT / ".github/workflows/mmf-excel-smoke.yml").read_text(encoding="utf-8")

class ExcelSmokeContracts(unittest.TestCase):
    def test_only_versioned_template_copy_is_opened(self):
        self.assertIn("param()", SCRIPT)
        self.assertIn("Copy-Item -LiteralPath $template -Destination $copy", SCRIPT)
        self.assertEqual(2, SCRIPT.count("Workbooks.Open($copy, 0, $false)"))
        self.assertNotIn("Workbooks.Open($template", SCRIPT)
        self.assertIn("Original template hash changed", SCRIPT)

    def test_compile_and_runtime_are_separate_gates(self):
        for marker in ("VBA_COMPILE=PASS", "TRANSFER_CHRONOLOGY=PASS",
                       "SAVE_REOPEN=PASS", "MMF_EXCEL_SMOKE=PASS"):
            self.assertIn(marker, SCRIPT)
        self.assertIn("if ($compile.Enabled) { throw", SCRIPT)
        self.assertEqual(2, SCRIPT.count("$excel.Run($macro)"))

    def test_no_untrusted_pr_trigger_or_generic_runner(self):
        self.assertNotIn("pull_request", WORKFLOW)
        self.assertIn("runs-on: [self-hosted, Windows, mmf-excel]", WORKFLOW)
        self.assertIn("github.ref == 'refs/heads/fix/mmf-summary-validation-20261130'", WORKFLOW)
        self.assertIn("persist-credentials: false", WORKFLOW)

    def test_missing_opt_in_is_failure_not_runtime_pass(self):
        self.assertIn("vars.MMF_EXCEL_RUNNER_ENABLED", WORKFLOW)
        self.assertIn("Excel runtime NOT RUN", WORKFLOW)
        self.assertIn("exit 1", WORKFLOW)
        self.assertIn("needs: runner-gate", WORKFLOW)

if __name__ == "__main__":
    unittest.main()
