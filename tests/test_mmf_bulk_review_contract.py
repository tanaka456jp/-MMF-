"""Static review bulk-entry contracts and synthetic selection model."""
import unittest
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
MOD = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")

class BulkReviewContracts(unittest.TestCase):
    def test_buttons_and_existing_review_upgrade(self):
        for macro in ("MMF銘柄_口座一括", "MMF銘柄_為替一括", "MMF銘柄_金額一括", "MMF銘柄_未確認集計"):
            self.assertIn('Public Sub ' + macro + '()', MOD)
            self.assertIn('"' + macro + '"', MOD)
        self.assertIn("Call MMF銘柄_一括ボタン更新", MOD)

    def test_scope_and_duplicates(self):
        self.assertIn('Application.Intersect(sel, ws.Range("A5:W" & last))', MOD)
        self.assertIn("If Not ws.Rows(rr).Hidden Then", MOD)
        self.assertIn("If Not rows.Exists(CStr(rr)) Then", MOD)
        self.assertIn("vbDefaultButton3", MOD)

    def test_existing_and_locked_fields_are_preserved(self):
        self.assertIn("If cell.HasFormula Or Not IsEmpty(cell.Value2) Then GoTo SkipRow", MOD)
        self.assertIn("If cell.Locked Then GoTo SkipRow", MOD)
        self.assertIn("既に計算済みです。確認表からの一括変更はできません。", MOD)

    def test_manual_account_choice_and_confirmed_native_default(self):
        self.assertIn('If answer = vbYes Then chosen = "一般口座" Else chosen = "特定口座"', MOD)
        self.assertIn("原本取込時は特定記載で初期判定します", MOD)
        native = MOD.split("Private Function MMF銘柄_原本口座候補(", 1)[1].split("End Function", 1)[0]
        self.assertIn('ElseIf InStr(1, note, "特定", vbTextCompare) > 0', native)
        self.assertIn('Else\n        MMF銘柄_原本口座候補 = "一般口座"', native)

    def test_rate_direction_and_precedence(self):
        self.assertIn('If UCase$(MMF銘柄_文字(ws.Cells(r, 3).Value2)) = "JPY" Then GoTo SkipRow', MOD)
        self.assertIn("If Not IsEmpty(ws.Cells(r, 11).Value2) Or Not IsEmpty(ws.Cells(r, 13).Value2) Then GoTo SkipRow", MOD)
        self.assertIn("If buy <= 0 Or sell <> 0 Then GoTo SkipRow", MOD)
        self.assertIn("If sell <= 0 Or buy <> 0 Then GoTo SkipRow", MOD)

    def test_amount_confirmation_and_rollback(self):
        self.assertIn("対象全件について取得費・譲渡額への手数料等の反映を確認", MOD)
        self.assertIn("For r = 1 To written", MOD)
        self.assertIn("cell.ClearContents", MOD)
        self.assertIn("If captured Then Application.EnableEvents = oldEvents", MOD)

    def test_model_only_updates_empty_visible_matching_rows(self):
        # selected twice, hidden, existing, sale, explicit yen and override
        rows = {5: (True, "", 1, 0, None, None), 6: (False, "", 1, 0, None, None),
                7: (True, "TTM", 1, 0, None, None), 8: (True, "", 0, 1, None, None),
                9: (True, "", 1, 0, 100, None), 10: (True, "", 1, 0, None, 150)}
        selected = [5, 5, 6, 7, 8, 9, 10]
        actual = [i for i in dict.fromkeys(selected) if rows[i][0] and not rows[i][1]
                  and rows[i][2] > 0 and rows[i][3] == 0 and rows[i][4] is None and rows[i][5] is None]
        self.assertEqual(actual, [5])

if __name__ == "__main__":
    unittest.main()
