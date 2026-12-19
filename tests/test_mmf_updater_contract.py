from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = (ROOT / "scripts/Test-MmfUpdater.ps1").read_text(encoding="utf-8")
WORKFLOW = (ROOT / ".github/workflows/mmf-excel-smoke.yml").read_text(encoding="utf-8")

class UpdaterAcceptanceContracts(unittest.TestCase):
    def test_pinned_package_and_isolated_project(self):
        self.assertIn("3D58408BD1E361DBE77D966E05C308562794659B28D3273A6CE40940C9CDF42D", SCRIPT)
        self.assertLess(SCRIPT.index("Updater package hash mismatch"), SCRIPT.index("Expand-Archive"))
        self.assertIn("'-ProjectRoot', $copyRoot, '-TestMode', '-TestRoot', $testRoot", SCRIPT)
        self.assertIn("deniedRoots=@($root)", SCRIPT)
        self.assertNotIn("LedgerPath", SCRIPT)
        self.assertNotIn("Setup_", SCRIPT)

    def test_requires_real_update_and_byte_exact_rollback(self):
        for marker in ("Expected old template with real update differences", "Updated component diff is not zero",
                       "MMF_UPDATER_ZERO_DIFF=PASS", "MMF_UPDATER_BACKUP_HASH=PASS",
                       "MMF_UPDATER_ROLLBACK_HASH=PASS", "Original template changed",
                       "'-RestorePoint',[string]$point.id,'-Apply'"):
            self.assertIn(marker, SCRIPT)
        self.assertIn("needs: [runner-gate, excel-fx, excel-smoke, candidate-build]", WORKFLOW)
        self.assertIn("MMF_UPDATER_ACCEPTANCE=PASS", SCRIPT)
