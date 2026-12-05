"""Whole-stage interruption contracts; actual Excel diagnostic must run separately."""
from pathlib import Path
import unittest
from copy import deepcopy
SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
T = SRC.split("Private Sub MMF銘柄_差分試算本体(",1)[1].split("End Sub",1)[0]
D = SRC.split("Public Function MMFDeltaRollbackSelfTest(",1)[1].split("End Function",1)[0]
C = SRC.split("Private Sub MMF銘柄_差分保全照合(",1)[1].split("End Sub",1)[0]
X = SRC.split("Private Function MMF銘柄_差分一時削除(",1)[1].split("End Function",1)[0]

class DeltaRollbackContracts(unittest.TestCase):
    def test_three_actual_checkpoints(self):
        for stage, anchor in [(1,"appendedLedgers.Add k, appended"),(2,"historyCount = MMF銘柄_差分履歴検証"),(3,"summaryCount = MMF銘柄_差分まとめ検証")]:
            marker = f"Call MMF銘柄_差分中断地点(injectStage, {stage})"
            self.assertLess(T.index(anchor), T.index(marker))
            self.assertLess(T.index(marker), T.index("trial.Delete"))
        self.assertIn("If injectStage <> 0 Then Err.Raise",T)
        self.assertIn("prepareBackup And injectStage <> 0",T)
        self.assertIn("failureNumber = vbObjectError + 982 And Not cleanupFailed",T)

    def test_cleanup_only_by_object_identity(self):
        self.assertIn("If live Is target Then",X)
        self.assertIn("live.Delete",X)
        self.assertNotIn("Worksheets(target.Name)",X)
        self.assertIn("If Not MMF銘柄_差分一時削除(trial) Then cleanupFailed = True",T)
        self.assertIn('If sh.Name Like "MMF_TMP_*" Then Err.Raise',D)

    def test_diagnostic_checks_originals_and_excel_state(self):
        self.assertIn("For stage = 1 To 3",D)
        self.assertIn("Call MMF銘柄_差分試算本体(False, stage, probeResult)",D)
        self.assertIn("Call MMF銘柄_差分保全照合(roster, contents)",D)
        for token in ("Sheets.Count <> roster.Count","CLng(sh.Visible)","ws.ProtectContents","ws.Range(CStr(record(0))).Formula","ws.Range(CStr(record(0))).Value2"):
            self.assertIn(token,C)
        self.assertIn("Application.AutomationSecurity <> oldSecurity",D)
        self.assertIn('MMFDeltaRollbackSelfTest = "PASS"',D)
        self.assertNotIn("ThisWorkbook.Save",D)

    def test_independent_disposable_transaction_model(self):
        original = {"ledger":[1],"history":[1],"summary":[1]}
        before = deepcopy(original)
        for fail_at in range(1,4):
            stage = deepcopy(original)
            try:
                for i,k in enumerate(stage,1):
                    stage[k].append(2)
                    if i == fail_at:
                        raise RuntimeError("injected")
            except RuntimeError:
                stage.clear()
            self.assertEqual(stage,{})
            self.assertEqual(original,before)

if __name__ == "__main__":
    unittest.main()
