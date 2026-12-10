from pathlib import Path
import re
import unittest

ROOT = Path(__file__).resolve().parents[1]
VBA = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8-sig")
SCRIPT = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")

class ScopedTrialDiagnosticContract(unittest.TestCase):
    def test_fixed_phase_labels_and_synthetic_only_failure_output(self):
        block = VBA.split("Private Function MMF銘柄_限定追加試算(", 1)[1].split("End Function", 1)[0]
        phases = re.findall(r'mScopedTrialStage = "([a-z]+)"', block)
        self.assertEqual(len(phases), len(set(phases)))
        for phase in ("opening", "backup", "fxacquire", "rebuild", "past", "append", "copyhistory", "summary", "scope", "exportexisting", "exportnew", "fxrestore", "cleanup"):
            self.assertIn(phase, phases)
        probe = VBA.split("Public Function MMFDeltaSyntheticScopedExportSelfTest(", 1)[1].split("End Function", 1)[0]
        self.assertLess(probe.index("Call MMF銘柄_限定合成隔離"), probe.index('stage = "export"'))
        self.assertIn('If stage = "export" And mScopedTrialStage <> "" Then stage = stage & mScopedTrialStage', probe)
        self.assertIn('Finish:\n    mScopedTrialStage = ""', probe)
        self.assertNotIn("Err.Description", probe)
        self.assertIn("^FAIL_[a-z]+_-?[0-9]+$", SCRIPT)
        self.assertIn("Scoped input hash changed", SCRIPT)
        self.assertIn("Scoped output hash changed", SCRIPT)

if __name__ == "__main__":
    unittest.main()
