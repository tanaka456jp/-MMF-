"""Integrated delta stage: structural contracts and independent mismatch model."""
from pathlib import Path
import unittest

SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
T = SRC.split("Private Sub MMF銘柄_差分試算本体(", 1)[1].split("End Sub", 1)[0]
I = SRC.split("Private Function MMF銘柄_差分一体照合(", 1)[1].split("End Function", 1)[0]
P = SRC.split("Private Sub MMF銘柄_差分追記検証(", 1)[1].split("End Sub", 1)[0]

class IntegratedDeltaContracts(unittest.TestCase):
    def test_one_state_used_for_history_and_summary(self):
        self.assertIn("appendedLedgers.Add k, appended", T)
        self.assertIn("Set ws = appendedLedgers(k)", I)
        self.assertIn("Set rebuilt = rebuiltLedgers(key)", I)
        self.assertIn("MMF銘柄_差分まとめ検証(ix, ledgers, appendedLedgers, created)", T)
        self.assertLess(T.index("historyCount = MMF銘柄_差分履歴検証"), T.index("integratedCount = MMF銘柄_差分一体照合"))
        self.assertLess(T.index("integratedCount = MMF銘柄_差分一体照合"), T.index("summaryCount = MMF銘柄_差分まとめ検証"))
        self.assertLess(T.index("summaryCount = MMF銘柄_差分まとめ検証"), T.index("trial.Delete"))

    def test_input_row_count_and_final_balances(self):
        for token in ("For c = 1 To 10", "For c = 1 To 25", "last - 4 <> expectedCount", "last <> CLng(nextRows(k)) - 1", "state = MMF銘柄_差分試算残高(ws, last)", "expected = finalStates(k)", "For c = 0 To 2"):
            self.assertIn(token, I)
        self.assertNotIn("ThisWorkbook.Save", I)
        self.assertIn("If ws Is original Then", I)
        self.assertIn('Not ws.Name Like "MMF_TMP_A####"', I)

    def test_hidden_registered_ledger_does_not_need_activation(self):
        self.assertNotIn("If original.Visible <> xlSheetVisible", P)
        self.assertIn("Set target = MMF銘柄_複製新規特定(original)", P)
        self.assertNotIn("Set target = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)", P)
        copy = SRC.split("Private Function MMF銘柄_複製新規特定(", 1)[1].split("End Function", 1)[0]
        self.assertNotIn("sourceWs.Activate", copy)
        self.assertIn("savedVisibility = sourceWs.Visible", copy)
        self.assertIn("sourceWs.Visible = savedVisibility", copy)
        self.assertIn("If sourceWs.Visible <> savedVisibility Then restoreFailed = True", copy)
        self.assertIn("If sh.Visible = xlSheetVisible Then Set anchor = sh", copy)
        self.assertIn("If Not (prior Is sh)", copy)
        self.assertIn("If target Is original Then", P)
        self.assertIn("target.Visible = xlSheetVisible", P)
        self.assertNotIn("original.Visible =", P)

    def test_independent_history_mismatch_examples(self):
        def matches(history, ledgers):
            grouped = {k: [] for k in ledgers}
            for account, trade in history:
                if account not in grouped:
                    return False
                grouped[account].append(trade)
            return grouped == ledgers
        old = ("buy", 10, 100)
        extra = ("buy", 5, 70)
        ledgers = {"general": [old, extra], "specific": [old]}
        self.assertTrue(matches([("general", old), ("specific", old), ("general", extra)], ledgers))
        self.assertFalse(matches([("general", old), ("specific", old), ("specific", extra)], ledgers))
        self.assertFalse(matches([("general", old), ("specific", old)], ledgers))

if __name__ == "__main__":
    unittest.main()
