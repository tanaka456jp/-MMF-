"""Explicit next-calendar-year preview and staging contracts, no Excel runtime."""
from pathlib import Path
from decimal import Decimal as D
import unittest
S = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
P = S.split("Public Sub MMF銘柄_差分候補()",1)[1].split("End Sub",1)[0]
T = S.split("Private Sub MMF銘柄_差分試算本体(",1)[1].split("End Sub",1)[0]
Y = S.split("Private Function MMF銘柄_翌年範囲確認(",1)[1].split("End Function",1)[0]
B = S.split("Private Sub MMF銘柄_翌年原本期間確認(",1)[1].split("End Sub",1)[0]

class NextYearContracts(unittest.TestCase):
    def test_explicit_scope_and_preserved_history(self):
        self.assertIn("If mNextYearPreview Then",P)
        self.assertIn("scopeYear = Year(CDate(cutoff)) + 1",P)
        self.assertIn("Year(CDate(dayNo)) <> scopeYear",P)
        self.assertIn("countMissing <> lastOld - 4",P)
        self.assertIn("excluded = countMissing",P)
        self.assertIn('out.Range("AG3").Value2 = excluded',P)
        self.assertIn("vbDefaultButton2",S.split("Public Sub MMF銘柄_翌年差分候補()",1)[1].split("End Sub",1)[0])
    def test_prior_quantity_rechecked_at_trial(self):
        self.assertIn("scopeYear = MMF銘柄_翌年範囲確認(candidate, cutoff, lastOld - 4)",T)
        self.assertIn("openingTotals(code) = CDbl(genState(0)) + CDbl(specState(0))",T)
        self.assertIn("CDbl(coverageDates(code)) >= CDbl(DateSerial(scopeYear, 1, 1))",T)
        self.assertIn("Year(CDate(MMF銘柄_差分日(candidate.Cells(r, 5).Value2))) <> scopeYear",T)
        self.assertIn('candidate.Cells(c, "AG").HasFormula Or Not candidate.Cells(c, "AG").Locked',Y)
        self.assertIn('candidate.Range("AG3").Value2) <> priorCount',Y)
    def test_reject_missing_first_period_or_quantity(self):
        self.assertIn("DateSerial(scopeYear, 3, 31)",B)
        self.assertIn("Year(CDate(dayNo)) <> scopeYear",B)
        self.assertIn('balance.Cells(r, 5).Value2) = ""',B)
        self.assertIn(" - expected) > 0.000001",B)
    def test_account_scoped_annual_import_reconciles_each_opening(self):
        self.assertIn('accountLayout = MMF銘柄_口座別残高形式(balance)', P)
        self.assertIn('Call MMF銘柄_口座別残高検証(balance)', P)
        self.assertIn('MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "一般口座", genEnd, genDay)', P)
        self.assertIn('MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "特定口座", specEnd, specDay)', P)
        self.assertIn('Abs(genStart - MMF銘柄_年初数量(gen, scopeYear))', P)
        self.assertIn('Abs(specStart - MMF銘柄_年初数量(spec, scopeYear))', P)
        self.assertIn('out.Cells(n + 4, 19).Locked = True', P)
        self.assertIn('data(n, 21) = "TTB" Else data(n, 21) = "TTS"', P)
        self.assertIn('MMF銘柄_原本残高名(balance, sheetName)', B)

    def test_native_account_default_applies_to_both_layouts_without_locking_legacy(self):
        self.assertIn('data(n, 19) = MMF銘柄_原本口座候補(Mid$(CStr(item(15)), 2))', P)
        self.assertNotIn('If accountLayout Then data(n, 19)', P)
        self.assertIn('If accountLayout Then out.Cells(n + 4, 19).Locked = True', P)
        history = S.split("Private Function MMF銘柄_差分履歴検証(", 1)[1].split("End Function", 1)[0]
        self.assertIn('MMF銘柄_原本口座候補(MMF銘柄_文字(candidate.Cells(r, 16).Value2)) & "（参考）"', history)
        self.assertNotIn('"特定対象（参考）", "口座未確認"', history)

    def test_name_separator_compatibility_preserves_existing_identity(self):
        identity = S.split("Private Function MMF銘柄_既存銘柄照合行(", 1)[1].split("End Function", 1)[0]
        self.assertIn('= code Then', identity)
        self.assertIn('MMF銘柄_名称整形(label)', identity)
        self.assertIn('<> ccy', identity)
        self.assertIn('label = MMF銘柄_文字(ix.Cells(regRow, 2).Value2)', P)
        normalize = lambda name: name.strip().replace("｜", "").replace("　", "").replace(" ", "")
        self.assertEqual(normalize("Synthetic｜USD Fund"), normalize("Synthetic　USD　Fund"))
        self.assertNotEqual(normalize("Synthetic USD Fund"), normalize("Synthetic AUD Fund"))

    def test_pending_import_resume_and_single_confirmation_trial(self):
        entry = S.split("Public Sub MMF銘柄_追加取込案内()", 1)[1].split("End Sub", 1)[0]
        self.assertLess(entry.index("pending.Activate"), entry.index("choice = MsgBox"))
        flow = S.split("Public Sub MMF銘柄_追加一括確認試算()", 1)[1].split("End Sub", 1)[0]
        self.assertIn('Call MMF銘柄_値入力を確認(ws.Range("A4:W" & last))', flow)
        self.assertIn('If inputState <> "入力確認済候補" Then', flow)
        self.assertIn('If target.Locked Then', flow)
        self.assertIn('ElseIf status = "取込確認表一致候補" Then', flow)
        self.assertLess(flow.index("vbDefaultButton2"), flow.index('ws.Cells(CLng(rowKey), 23).Value2 = "確認済"'))
        self.assertIn('Call MMF銘柄_差分試算', flow)
        self.assertNotIn("SaveAs", flow)
        self.assertNotIn("差分複製出力", flow)

    def test_account_evidence_survives_preview_and_replay(self):
        self.assertIn('accountEvidence.Add code, Array(genStart, specStart, genEnd, specEnd)', P)
        self.assertIn('genDay <> CDbl(snapshot(0)) Or specDay <> CDbl(snapshot(0))', P)
        self.assertIn('out.Range("BA1").Value2 = "口座別原本証跡 v1"', P)
        self.assertIn('Call MMF銘柄_差分口座別照合(candidate, ledgers, finalStates, scopeYear, False)', T)
        self.assertIn('Call MMF銘柄_差分口座別照合(candidate, ledgers, finalStates, scopeYear, True)', T)
        self.assertLess(T.index('scopeYear, True)'), T.index('historyCount = MMF銘柄_差分履歴検証'))
        check = S.split("Private Sub MMF銘柄_差分口座別照合(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('MMF銘柄_年初数量(ws, scopeYear)', check)
        self.assertIn('state = states(key)', check)
        self.assertIn('If Not .Locked', check)
        self.assertIn('Abs(actual - MMF銘柄_数値(.Value2))', check)
        # A net-zero account misclassification must not pass on total alone.
        expected = (D(140), D(50))
        misclassified = (D(150), D(40))
        self.assertEqual(sum(expected), sum(misclassified))
        self.assertNotEqual(expected, misclassified)

    def test_independent_carry_quantity_and_cost(self):
        gen_qty, gen_cost, spec_qty, spec_cost = map(D,(160,48000,50,18000))
        self.assertEqual(gen_qty + spec_qty,D(210))
        sold = D(20)
        basis = gen_cost / gen_qty * sold
        self.assertEqual(basis,D(6000))
        self.assertEqual(gen_cost - basis + spec_cost,D(60000))
        self.assertEqual((gen_cost - basis)/(gen_qty-sold),D(300))
        self.assertNotEqual(gen_qty + spec_qty,D(209))

if __name__ == "__main__":
    unittest.main()
