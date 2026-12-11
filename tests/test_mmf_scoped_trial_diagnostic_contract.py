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

    def test_append_failure_subphase_reports_only_fixed_labels_and_column(self):
        outer = VBA.split("Private Sub MMF銘柄_差分追記検証(", 1)[1].split("End Sub", 1)[0]
        inner = VBA.split("Private Sub MMF銘柄_差分追記本体(", 1)[1].split("End Sub", 1)[0]
        for phase in ("bounds", "copy", "rename", "snapshot", "probe", "rollbackinput", "rollbackformula", "write", "compare"):
            self.assertIn(f'mScopedAppendStage = "{phase}"', outer)
        for phase in ("bodyguard", "bodyempty", "bodyformulas", "bodyprepare", "bodyinput", "bodyformula", "bodyinject", "bodycalculate", "bodyvalidate", "bodyrestore"):
            self.assertIn(f'mScopedAppendStage = "{phase}"', inner)
        self.assertIn('IIf(r <= oldLast, "comparepast", "comparenew") & LCase$(Chr$(64 + col))', outer)
        self.assertIn("If probeError <> vbObjectError + 978 Then Err.Raise", outer)
        self.assertIn("inputRange.ClearContents", inner)
        self.assertIn("calcRange.FormulaR1C1 = oldFormulas", inner)
        probe = VBA.split("Public Function MMFDeltaSyntheticScopedExportSelfTest(", 1)[1].split("End Function", 1)[0]
        self.assertIn('stage = "exportappend" & mScopedAppendStage', probe)
        self.assertIn('mScopedAppendStage = ""', probe)

if __name__ == "__main__":
    unittest.main()
