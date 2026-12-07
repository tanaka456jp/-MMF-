"""Native ledger layout regression; all examples synthetic, no client data."""
import unittest
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
MOD = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")

class NativeImportContracts(unittest.TestCase):
    def test_formula_rejection_precedes_input_reading_or_ledger_commit(self):
        handler = MOD.split("Private Sub MMF銘柄_値入力を確認(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("source.HasFormula", handler)
        self.assertIn("If Not IsNull(hasFormula) Then", handler)
        self.assertIn("FORMULA_INPUT_MESSAGE", handler)
        self.assertIn('MMF銘柄_値入力を確認(src.Range("A" & headerRow', MOD)
        self.assertIn('MMF銘柄_値入力を確認(raw.Range("A1:L" & last))', MOD)
        self.assertIn('MMF銘柄_値入力を確認(ws.Range("A4:J" & last))', MOD)
        test = MOD.split("Public Function MMFDeltaSyntheticExportSelfTest()", 1)[1].split("End Function", 1)[0]
        self.assertIn('MMF銘柄_値入力を確認(raw.Range("A1:L" & lastRaw))', MOD)
        self.assertEqual(MOD.count('MMF銘柄_値入力を確認(balance.Range("A5:L"'), 3)
        carry = MOD.split("Public Sub MMF銘柄_移管翌年原本照合(", 1)[1].split("End Sub", 1)[0]
        self.assertLess(carry.index("MMF銘柄_値入力を確認"), carry.index("MMF銘柄_翌年原本期間確認"))
        self.assertEqual(test.count("Call MMF銘柄_合成入力数式拒否("), 5)

    def test_native_file_extensions_and_fallback(self):
        self.assertIn("*.xlsm;*.xlsx", MOD)
        self.assertIn("Call MMF銘柄_原本取込(source, sourceView)", MOD)
        self.assertIn("ReadOnly:=True", MOD)
        self.assertIn("Application.AutomationSecurity = 3", MOD)

    def test_actual_twelve_column_layout_and_metadata(self):
        for field in ("約定日", "取引区分", "買付数量", "買付単価", "売付数量",
                      "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁"):
            self.assertIn(field, MOD)
        self.assertIn('raw.Range("A6:L" & last).Value2', MOD)
        self.assertIn('Split(MMF銘柄_文字(raw.Range("A2").Value2), "｜")', MOD)

    def test_dedup_and_distributions_not_trades(self):
        for name in ("取引一覧（統合）", "分配金（参考）", "今回追加（*）"):
            self.assertIn(name, MOD)
        self.assertIn('Case "買", "買付", "再投資", "累投"', MOD)
        self.assertIn("allTrades.Add item", MOD)

    def test_native_stage_preserves_uncertainties(self):
        self.assertIn('ccy, Empty, dt, kind', MOD)
        self.assertIn('a(r, 6), a(r, 7), Empty, Empty', MOD)
        self.assertIn('MMF銘柄_原本口座候補(note) & "（参考）"', MOD)
        self.assertIn('取込確認が既にあります', MOD)
        self.assertIn('If staged Then', MOD)

    def test_opening_not_zero_filled_for_reviewed_data(self):
        self.assertIn("If reviewed Then Set openings = MMF銘柄_期首読込", MOD)
        self.assertIn("If reviewed Then opening = openings(key)", MOD)
        for cell, pos in (("B4",0), ("D4",1), ("F4",2)):
            self.assertIn(f'ws.Range("{cell}").Value2 = opening({pos})', MOD)
        self.assertIn("qty > 0 And (fx <= 0 Or yen <= 0)", MOD)
        self.assertIn("期首口座別数量合計と原本逆算数量が不一致", MOD)

    def test_review_protects_source_fields_and_lists_pending_securities(self):
        self.assertIn('review.Cells.Locked = True', MOD)
        self.assertIn('review.Protect Password:="1234", AllowFiltering:=True', MOD)
        self.assertIn('opening.Cells.Locked = True', MOD)
        self.assertIn('opening.Range("E5:H" & 4 + allOpening.Count).Locked = False', MOD)
        self.assertIn('取込確認中の銘柄コード', MOD)
        self.assertIn('確認待ち', MOD)
        self.assertIn('If reviewed Then Call MMF銘柄_確認待ち表示解除', MOD)

    def test_account_scoped_balance_formulas_are_independently_checked(self):
        validator = MOD.split("Private Sub MMF銘柄_口座別残高検証(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('balance.Range("A5:G" & last)', validator)
        self.assertIn('balance.Range("K5:L" & last)', validator)
        self.assertIn('balance.Range("H5:J5")', validator)
        self.assertIn('StrComp(CStr(balance.Cells(r, c).Formula), expectedFormula', validator)
        self.assertIn('difference = CDbl(balance.Cells(r, 4).Value2) - CDbl(balance.Cells(r, 5).Value2) - delta', validator)
        self.assertIn('If Abs(difference) > 0.000001', validator)
        self.assertIn('sheetName & "／全体"', MOD)
        parser = MOD.split("Private Function MMF銘柄_原本期首(", 1)[1].split("End Function", 1)[0]
        self.assertIn('sourceDelta = MMF銘柄_数値(balance.Cells(r, 6).Value2) - MMF銘柄_数値(balance.Cells(r, 7).Value2)', parser)
        self.assertIn('Abs(delta - sourceDelta)', parser)

    def test_account_and_fx_prefill_preserves_review_and_override(self):
        account = MOD.split("Private Function MMF銘柄_原本口座候補(", 1)[1].split("End Function", 1)[0]
        self.assertLess(account.index('note Like "一般口座*"'), account.index('ElseIf InStr(1, note, "特定", vbTextCompare) > 0'))
        self.assertIn('InStr(1, note, "特定対象記載なし", vbTextCompare) > 0', account)
        self.assertIn('Else\n        MMF銘柄_原本口座候補 = "一般口座"', account)
        self.assertIn('MMF銘柄_原本口座候補("") <> "一般口座"', MOD)
        self.assertIn('MMF銘柄_原本口座候補("備考：特定口座") <> "特定口座"', MOD)
        self.assertIn('item(3) = MMF銘柄_原本口座候補(note)', MOD)
        self.assertIn('item(11) = "TTB" Else item(11) = "TTS"', MOD)
        self.assertIn('rate = MMF銘柄_数値(a(r, 13))', MOD)
        self.assertIn('P5:P', MOD)

    def test_account_specific_reconciliation_and_manual_opening(self):
        helper = MOD.split("Private Function MMF銘柄_口座別期首(", 1)[1].split("End Function", 1)[0]
        self.assertIn('sheetName & "／" & acct', helper)
        self.assertIn('MMF銘柄_原本口座候補(MMF銘柄_文字(a(i, 10)))', helper)
        self.assertIn('Abs(grossBuy - MMF銘柄_数値(balance.Cells(r, 6).Value2))', helper)
        self.assertIn('Abs(grossSell - MMF銘柄_数値(balance.Cells(r, 7).Value2))', helper)
        self.assertIn('CDbl(genOpening) + CDbl(specOpening) - expected', MOD)
        self.assertIn('口座別の開始数量が原本と不一致', MOD)
        self.assertIn('原本の口座別開始数量（参考）', MOD)

    def test_simple_navigation_does_not_bypass_confirmation(self):
        flow = MOD.split("Public Sub MMF銘柄_開始残高から計算()", 1)[1].split("End Sub", 1)[0]
        self.assertIn('MMF銘柄_値入力を確認(review.Range', flow)
        self.assertIn('MMF銘柄_値入力を確認(opening.Range', flow)
        self.assertLess(flow.index('vbDefaultButton2'), flow.index('review.Range("P5:P" & last).Value2 = "確認済"'))
        self.assertIn('口座が不明な明細だけ確認', flow)
        self.assertIn('Call MMF銘柄_確認済計算', flow)
        self.assertIn('Call MMF銘柄_詳細表示(False)', MOD)
        self.assertIn('Call MMF銘柄_開始詳細表示(menu, False)', MOD)

    def test_snapshot_model(self):
        trades = [(1,10,0),(2,5,0),(3,0,8),(4,3,0)]
        snapshots = [(2,115),(4,110)]
        opening = snapshots[0][1] - sum(b-s for d,b,s in trades if d<=snapshots[0][0])
        self.assertEqual(opening,100)
        for date, reported in snapshots:
            self.assertEqual(opening + sum(b-s for d,b,s in trades if d<=date), reported)
        self.assertIn("baseQty = MMF銘柄_数値(balance.Cells(r, 4).Value2) - CDbl(balance.Cells(r, 8).Value2)", MOD)
        self.assertIn("Abs(expected - MMF銘柄_数値(balance.Cells(r, 4).Value2))", MOD)

    def test_reviewed_calculation_requires_explicit_confirmation(self):
        self.assertIn('MMF銘柄_文字(a(r, 16)) <> "確認済"', MOD)
        self.assertIn('MMF銘柄_文字(ws.Cells(r, 8).Value2) <> "確認済"', MOD)
        self.assertIn('If acct <> "一般口座" And acct <> "特定口座"', MOD)
        self.assertIn('円貨額、指定レートまたは為替区分が必要', MOD)

if __name__ == "__main__":
    unittest.main()
