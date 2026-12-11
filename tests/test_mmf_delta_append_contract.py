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
        self.assertIn("Set target = MMF銘柄_複製新規特定(original)", PROBE)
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

    def test_disposable_historical_chain_preserved_before_and_after_append(self):
        guard = SRC.split("Private Sub MMF銘柄_差分複製過年度確認(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('If target Is original Or Not target.Name Like "MMF_TMP_A####"', guard)
        self.assertIn('target.Range("K12:Y" & oldLast).FormulaR1C1 = formulas', guard)
        self.assertIn("If rebind And allowRebind Then", guard)
        self.assertIn("Application.CalculateFullRebuild", guard)
        self.assertIn("MMF銘柄_差分計算一致(results(r, c), actual(r, c))", guard)
        self.assertIn('MMF銘柄_差分保全配列(formulas, original.Range("K12:Y" & oldLast).FormulaR1C1)', guard)
        self.assertIn('MMF銘柄_差分保全配列(results, original.Range("K12:Y" & oldLast).Value2)', guard)
        self.assertNotIn('original.Range("K12:Y" & oldLast).FormulaR1C1 =', guard)
        self.assertEqual(3, PROBE.count("Call MMF銘柄_差分複製過年度確認"))
        self.assertLess(PROBE.index('"clonepre"'), PROBE.index("oldLast, True)"))
        self.assertLess(PROBE.index('"cloneafterrollback"'), PROBE.index("oldLast, False)"))
        self.assertLess(PROBE.index("oldLast, False)"), PROBE.index('"cloneafterwrite"'))
        self.assertIn("originalResult, originalFormulas, False)", PROBE)
        self.assertIn('target.Range("K12:Y" & oldLast).FormulaR1C1 = priorFormulas', APPEND)

    def test_copy_identity_is_not_sheet_position(self):
        helper = SRC.split("Private Function MMF銘柄_複製新規特定(", 1)[1].split("End Function", 1)[0]
        self.assertIn("before.Add sh.Name, sh", helper)
        self.assertIn("If sh.Visible = xlSheetVisible Then Set anchor = sh", helper)
        self.assertIn("sourceWs.Copy Before:=anchor", helper)
        self.assertIn("If savedVisibility <> xlSheetVisible Then sourceWs.Visible = xlSheetVisible", helper)
        self.assertIn("If sourceWs.Visible <> savedVisibility Then sourceWs.Visible = savedVisibility", helper)
        self.assertIn("If Not before.Exists(sh.Name) Then", helper)
        self.assertIn("sh.Visible = xlSheetVisible", helper)
        self.assertIn("sh.Delete", helper)
        self.assertIn("ThisWorkbook.Worksheets.Count <> n + 1", helper)
        self.assertIn("If Not (prior Is sh)", helper)
        self.assertIn("If added <> 1 Or found Is Nothing", helper)
        self.assertNotIn("ActiveSheet", helper)
        self.assertNotIn(".Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)", SRC)
        self.assertEqual(6, SRC.count(" = MMF銘柄_複製新規特定(") - 1)  # six production calls, plus fixture
        fixture = SRC.split("Private Sub MMF銘柄_非表示末尾複製自己試験()", 1)[1].split("End Sub", 1)[0]
        self.assertIn("tail.Visible = xlSheetVeryHidden", fixture)
        self.assertIn("src.Visible = xlSheetHidden", fixture)
        self.assertIn("clone Is src Or clone Is tail", fixture)
        self.assertIn('tail.Range("B4").Value2 <> 190#', fixture)
        self.assertIn("ThisWorkbook.Worksheets.Count <> originalCount", fixture)
        self.assertIn("Set src = ThisWorkbook.Worksheets.Add(After:=anchor)", fixture)
        self.assertIn("Set tail = ThisWorkbook.Worksheets.Add(After:=src)", fixture)
        self.assertIn("ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count) Is tail", fixture)
        self.assertIn("If Not before.Exists(sh.Name) Then", fixture)
        self.assertIn("sh.Visible = xlSheetVisible", fixture)
        self.assertIn("sh.Delete", fixture)
        self.assertNotIn("src.Move", fixture)
        self.assertIn('mScopedAppendStage = "cleanup" & failStage', fixture)
        scoped = SRC.split("Public Function MMFDeltaSyntheticScopedExportSelfTest(", 1)[1].split("End Function", 1)[0]
        self.assertIn("Call MMF銘柄_非表示末尾複製自己試験", scoped)

if __name__ == "__main__":
    unittest.main()
