from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
BUILD = (ROOT / "scripts/Build-MmfCandidate.ps1").read_text(encoding="utf-8-sig")
WORKFLOW = (ROOT / ".github/workflows/mmf-excel-smoke.yml").read_text(encoding="utf-8")

class CandidateContracts(unittest.TestCase):
    def test_build_uses_only_clean_template_and_compiled_sources(self):
        for token in ("git -C $root status --porcelain --untracked-files=no",
                      "Copy-Item -LiteralPath $template -Destination $copy",
                      "if ($compile.Enabled) { throw",
                      "$excel.Workbooks.Open($copy, 0, $true)",
                      "$actual -cne $wanted.Body", "Original template hash changed"):
            self.assertIn(token, BUILD)
        self.assertNotIn("LedgerPath", BUILD)
        self.assertNotIn("MMFLocalPrivateAcceptance", BUILD)
        self.assertIn("candidate-not-final", BUILD)

    def test_candidate_artifact_requires_both_runtime_jobs(self):
        job = WORKFLOW.split("  candidate-build:", 1)[1]
        self.assertIn("needs: [runner-gate, excel-fx, excel-smoke]", job)
        self.assertIn("if: success()", job)
        self.assertIn("actions/upload-artifact@v4", job)
        self.assertIn("retention-days: 7", job)
        self.assertIn("if-no-files-found: error", job)
        self.assertNotIn("Test-MmfPrivateLedger.ps1 -LedgerPath", job)

    def test_candidate_builder_has_single_initialization_and_exact_revision_guard(self):
        self.assertEqual(BUILD.count("$project = Get-Content"), 1)
        self.assertEqual(BUILD.count("try {\n    Copy-Item"), 1)
        self.assertEqual(BUILD.count("$expected = @{}"), 1)
        self.assertIn("$revision -cnotmatch '^[0-9a-f]{40}$')", BUILD)
        self.assertNotIn("$FxOnly", BUILD)
        self.assertIn("Parser]::ParseFile", WORKFLOW)
