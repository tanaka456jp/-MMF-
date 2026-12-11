"""Append/rollback on a disposable copy: source contracts plus independent fault model."""
from pathlib import Path
import unittest

SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
TRIAL = SRC.split("Private Sub MMF銘柄_差分試算本体(", 1)[1].split("End Sub", 1)[0]
PROBE = SRC.split("Private Sub MMF銘柄_差分追記検証(", 1)[1].split("End Sub", 1)[0]
APPEND = SRC.split("Private Sub MMF銘柄_差分追記本体(", 1)[1].split("End Sub", 1)[0]

def append_model(rows, formulas, extra, inject=False):
    start = len(rows)
    old = formulas[:]
    try:
        rows.extend(extra)
        formulas.extend(["computed"] * len(extra))
        if inject:
            raise ValueError("injected")
    except ValueError:
        del rows[start:]
        formulas[:] = old
        raise

class DeltaAppendContracts(unittest.TestCase):
    def test_independent_fault_and_retry(self):
        rows, formulas = [("buy", 10)], ["original"]
        with self.assertRaisesRegex(ValueError, "injected"):
            append_model(rows, formulas, [("sell", 2)], True)
        self.assertEqual(rows, [("buy", 10)])
        self.assertEqual(formulas, ["original"])
        append_model(rows, formulas, [("sell", 2)])
        self.assertEqual(rows, [("buy", 10), ("sell", 2)])

    def test_only_disposable_copy_can_be_modified(self):
        self.assertIn("original.Copy After:=ThisWorkbook.Worksheets", PROBE)
        self.assertIn("created.Add target", PROBE)
        self.assertIn('Not target.Name Like "MMF_TMP_A####"', APPEND)
        self.assertIn("MMF銘柄_登録行(target) <> 0", APPEND)
        self.assertIn("Application.CountA(inputRange) <> 0", APPEND)
        self.assertIn("target.Parent Is ThisWorkbook", APPEND)
        self.assertIn("oldLast + added.Count", APPEND)
        self.assertNotIn("ThisWorkbook.Save", APPEND)

    def test_fault_is_after_write_and_restore_is_checked(self):
        self.assertLess(APPEND.index("inputRange.Value2 = data"), APPEND.index("If injectFailure Then"))
        self.assertLess(APPEND.index("calcRange.FormulaR1C1 = newFormulas"), APPEND.index("If injectFailure Then"))
        self.assertIn("inputRange.ClearContents", APPEND)
        self.assertIn("calcRange.FormulaR1C1 = oldFormulas", APPEND)
        self.assertIn("If restoreFailed Then", APPEND)
        self.assertIn("probeError <> vbObjectError + 978", PROBE)
        self.assertIn("中断後に入力値が残っています", PROBE)
        self.assertIn("MMF銘柄_差分計算一致(oldFormulas", PROBE)
        self.assertLess(PROBE.index("oldLast, True)"), PROBE.index("oldLast, False)"))

    def test_matches_rebuilt_and_preserves_original(self):
        self.assertIn("For col = 1 To 25", PROBE)
        self.assertIn("rebuilt.Cells(r, col).Value2, target.Cells(r, col).Value2", PROBE)
        self.assertIn("originalInput(r - 11, col), original.Cells(r, col).Value2", PROBE)
        self.assertIn("originalResult(r - 11, col - 10), original.Cells(r, col).Value2", PROBE)
        self.assertIn("一時台帳への直接参照を転記できません", APPEND)
        self.assertIn('MMF銘柄_差分追記検証(ws, trial, added, oldLast, "MMF_TMP_A"', TRIAL)
        self.assertLess(TRIAL.index("Call MMF銘柄_差分追記検証"), TRIAL.index("trial.Delete"))
        self.assertLess(TRIAL.index("Call MMF銘柄_差分追記検証"), TRIAL.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"))

    def test_recovery_requires_identical_input_and_formula_and_keeps_strict_result_gate(self):
        start = APPEND.index("mScopedAppendStage = \"bodyvalidate\"")
        recovery = APPEND.index("If needsRecalc Then")
        self.assertLess(start, recovery)
        self.assertLess(APPEND.index("rebuilt.Cells(r, col).Value2, target.Cells(r, col).Value2"), recovery)
        self.assertIn('calcRange.Formula = canonicalFormulas', APPEND)
        self.assertIn('target.Range("K12:Y" & lastRow).Calculate', APPEND)
        self.assertIn("MMF銘柄_差分計算一致(newFormulas(r, col), actualFormulas(r, col))", APPEND)
        self.assertIn('MMF銘柄_文字(target.Cells(r, "K").Value2) <> "OK"', APPEND[recovery:])
        self.assertIn('Err.Raise vbObjectError + 977', APPEND[recovery:])
        self.assertIn("rebuilt.Cells(r, col).Value2, target.Cells(r, col).Value2", PROBE)
        self.assertIn("calcRange.FormulaR1C1 = oldFormulas", APPEND)

if __name__ == "__main__":
    unittest.main()
