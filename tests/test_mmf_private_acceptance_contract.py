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

    def test_import_and_actual_rate_checks(self):
        self.assertIn("Call MMF銘柄_取込実行(False)", SCRIPT)
        self.assertIn("If seen.Exists(k) Then GoTo Failed", SCRIPT)
        self.assertIn("If countRaw <> last - 4 Then GoTo Failed", SCRIPT)
        self.assertIn("Call MMF為替_必要年取得(review)", SCRIPT)
        self.assertIn("If CDbl(rate) <= 0# Then GoTo Failed", SCRIPT)
        self.assertIn("If Not IsEmpty(opening.Cells(r, c).Value2) Then GoTo Failed", SCRIPT)
        self.assertNotIn("Call MMF銘柄_取込実行(True)", SCRIPT)
