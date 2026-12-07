"""Transfer candidate journal and rollover; source contracts, not an Excel run."""
from pathlib import Path
from decimal import Decimal as D
import unittest
ROOT=Path(__file__).resolve().parents[1]
S=(ROOT/"source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")
SEC=(ROOT/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
A=(ROOT/"source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8")
P=(ROOT/"source/standard/ModuleMMFPrint.bas").read_text(encoding="utf-8")
W=(ROOT/"source/document/ThisWorkbook.cls").read_text(encoding="utf-8")
J=S.split("Public Sub MMF移管_履歴候補作成()",1)[1].split("End Sub",1)[0]
V=S.split("Private Function MMF移管_履歴検証(",1)[1].split("End Function",1)[0]
R=S.split("Public Sub MMF移管_繰越候補作成()",1)[1].split("End Sub",1)[0]
class TransferJournal(unittest.TestCase):
    def test_paired_balances_and_replay(self):
        for token in ("MMF移管_履歴再計算(src",".Cells.Locked = True",".Protect Password","MMF移管_履歴検証(journal"):
            self.assertIn(token,J)
        self.assertIn("MMF移管_履歴再計算(journal",V)
        self.assertIn("MMF移管_履歴値照合",V)
        self.assertIn("移管損益が計上されています",S)
        self.assertNotIn("ThisWorkbook.Save",J)
    def test_guard_blocks_legacy_paths(self):
        for proc in ("Private Sub MMF銘柄_取込実行(", "Public Sub MMF銘柄_繰越候補()", "Public Sub MMF銘柄_差分候補()", "Private Sub MMF銘柄_差分試算本体(", "Private Function MMF銘柄_新規差分試算本体()"):
            self.assertIn("Call MMF移管_通常処理停止",SEC.split(proc,1)[1].split("End "+("Function" if "Function" in proc else "Sub"),1)[0])
        self.assertIn("Call MMF移管_通常処理停止",A.split("Public Function MMF口座_まとめ更新(",1)[1].split("End Function",1)[0])
        self.assertIn("Call MMF移管_通常処理停止",P.split("Private Function MMF印刷_更新本体(",1)[1].split("End Function",1)[0])
        self.assertIn("Call MMF移管_通常処理停止",W.split("Private Sub Workbook_BeforePrint(",1)[1].split("End Sub",1)[0])
    def test_rollover_requires_year_end_and_replay(self):
        for token in ("MMF移管_履歴検証(journal","DateSerial(yearNo - 1, 12, 31)","CDbl(rec(0)) > closing","対象銘柄のみ","b(0), b(1), b(2), unit", "MMF移管_繰越残高抽出(journal, result, closing)", "a = snapshot(2): b = snapshot(3)", "unit = Empty", "If CDbl(b(0)) > 0# Then unit = CDbl(b(2)) / CDbl(b(0))", "年末までの全履歴収録は利用者確認","a(0), a(1), a(2), Empty"):
            self.assertIn(token,R)
        self.assertNotIn("ThisWorkbook.Save",R)
    def test_year_end_uses_unified_history(self):
        f=S.split("Public Function MMF移管_年末残高候補(",1)[1].split("End Function",1)[0]
        for token in ("Set result = MMF移管_繰越統合履歴()", "MMF移管_繰越残高抽出(journal, result"):
            self.assertIn(token,f)
        g=S.split("Private Function MMF移管_繰越統合履歴()",1)[1].split("End Function",1)[0]
        for token in ("MMF移管_繰越履歴選択(ThisWorkbook)", "MMF移管_統合履歴候補()", "MMF移管_追加入力候補(inputWs, allowEmpty:=True)"):
            self.assertIn(token,g)
        h=S.split("Private Function MMF移管_繰越残高抽出(",1)[1].split("End Function",1)[0]
        self.assertIn("MMF移管_基準日残高抽出(result",h)
        self.assertIn('journal.Range("B5").Value2',h)
        selector=S.split("Private Function MMF移管_繰越履歴選択(",1)[1].split("End Function",1)[0]
        for token in ("追加入力表が複数あります", "追加まとめ候補の元入力がありません", "ws.ProtectContents", 'ws.Range("A1").HasFormula', "Set MMF移管_繰越履歴選択 = inputWs"):
            self.assertIn(token,selector)
        self.assertIn("Set result = MMF移管_繰越統合履歴()",R)
        self.assertLess(R.index("Set result = MMF移管_繰越統合履歴()"),R.index("CDbl(rec(0)) > closing"))
        for marker in ("繰越追加なし FAIL", "繰越改名入力検出 FAIL", "繰越複数入力拒否 FAIL", "繰越元入力欠落拒否 FAIL", "繰越追加年末残高 FAIL", "繰越追加翌年残高 FAIL"):
            self.assertIn(marker,S)
    def test_append_combined_candidate_preserves_history(self):
        f=S.split("Public Function MMF移管_追加統合候補(",1)[1].split("End Function",1)[0]
        for token in ("MMF移管_統合履歴候補()", "MMF移管_統合残高候補()", "MMF移管_追加境界照合(prior, state)", "MMF移管_追加試算(state(5), state(6)", "MMF移管_追加連結(prior, later)"):
            self.assertIn(token,f)
        g=S.split("Private Function MMF移管_追加連結(",1)[1].split("End Function",1)[0]
        self.assertIn("CDbl(rec(0)) <= lastDay",g)
        self.assertNotIn("prior.Add",g)
        self.assertNotIn(".Save",f+g)
        self.assertLess(f.index("MMF移管_追加境界照合"),f.index("MMF移管_追加試算"))
        h=S.split("Private Sub MMF移管_追加境界照合(",1)[1].split("End Sub",1)[0]
        for token in ("CDbl(rec(0)) <> CDbl(state(4))", "actual = rec(4 + a): expected = state(5 + a)", "CDbl(actual(i)) <> CDbl(expected(i))", "IsEmpty(rec(8)) <> IsEmpty(state(7))", "CDbl(rec(8)) <> CDbl(state(7))"):
            self.assertIn(token,h)
        for token in (".Save", ".Range(", ".Cells(", ".Delete"):
            self.assertNotIn(token,h)
        self.assertIn("Call MMF移管_追加境界自己試験",S)
        for marker in ("追加境界部分売却 FAIL", "追加境界全売却 FAIL", "追加境界特定残高 FAIL", "追加境界特定改変拒否 FAIL", "追加境界一般改変拒否 FAIL", "追加境界単価改変拒否 FAIL", "追加境界日付改変拒否 FAIL", "追加移管拒否 FAIL"):
            self.assertIn(marker,S)
    def test_integration_staging_copy_only(self):
        f=S.split("Private Sub MMF移管_統合保存出力(",1)[1].split("End Sub",1)[0]
        for marker in ("target Is ThisWorkbook", "target.ReadOnly", "既存統合保存表を上書きしません", "target.Worksheets.Add", ".Protect Password", "MMF移管_統合保存照合(ws, joined)", "If Not ws Is Nothing Then ws.Delete"):
            self.assertIn(marker,f)
        self.assertNotIn(".Save",f)
        for stage in (1,2,3):
            self.assertIn(f"MMF移管_統合保存中断(injectStage, {stage})",f)
        for marker in ("Application.EnableEvents = oldEvents", "target.Worksheets.Count <> sheetCount", "rollbackFailed", "existing.Range", "previousSheet.Activate"):
            self.assertIn(marker,f)
        g=S.split("Private Sub MMF移管_統合保存自己試験()",1)[1].split("End Sub",1)[0]
        for marker in ("For stage = 1 To 3", "統合複製中断復元 FAIL", "統合複製既存値保全 FAIL", "統合複製数式設定保全 FAIL", "統合複製改名二重保存拒否 FAIL"):
            self.assertIn(marker,g)
        for marker in ("original.SaveCopyAs copyPath", "copyBook.Save", "ReadOnly:=True", "統合複製再読込 FAIL", "統合保存改変拒否 FAIL", "統合複製原本保全 FAIL", "fs.DeleteFolder folder"):
            self.assertIn(marker,g)
        self.assertIn("Call MMF移管_統合保存自己試験",S)
        self.assertIn("MMF移管_統合保存範囲出力(ws, joined, 1)", f)
        writer = S.split("Private Sub MMF移管_統合保存範囲出力(", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertIn("Resize(UBound(data, 1), 19)", writer)
        self.assertIn('Range("R" & firstRow & ":S" & lastRow)', writer)
        for marker in ("統合保存取引実額 FAIL", "統合保存証跡ID FAIL", "統合保存既存未収録 FAIL", "統合保存ID改変拒否 FAIL"):
            self.assertIn(marker,g)
        calc=S.split("Public Function MMF移管_時系列試算(",1)[1].split("End Function",1)[0]
        self.assertIn("generalUnit, q, fx, yen, Trim$(CStr(ev(7))), tradeId",calc)
        self.assertIn("evidence, tradeId)",S)
        row=S.split("Private Function MMF移管_統合保存行(",1)[1].split("End Function",1)[0]
        self.assertIn("q, fx, yen, proof, tradeId)",row)
    def test_legacy_trade_projection_preserves_signed_yen_profit(self):
        f=S.split("Private Function MMF移管_既存履歴投影(",1)[1].split("End Function",1)[0]
        self.assertIn("result.Add MMF移管_既存取引行",f)
        g=S.split("Private Function MMF移管_既存取引行(",1)[1].split("End Function",1)[0]
        for token in ('ws.Cells(r, "M").Value2', 'ws.Cells(r, "N").Value2', 'ws.Cells(r, "O").Value2', 'ws.Cells(r, "P").Value2', 'ws.Cells(r, "R").Value2', 'ws.Cells(r, "S").Value2', "profit = CDbl(raw)", "yen - basis", "台帳参照:", "Empty, profit, unit"):
            self.assertIn(token,g)
        self.assertNotIn(".Value2 =",g)
        self.assertNotIn(".Save",g)
        self.assertIn("Call MMF移管_既存投影自己試験",S)
        for marker in ("既存買付保存 FAIL", "既存売却損失保存 FAIL", "既存証跡区分 FAIL", "既存損益不一致拒否 FAIL"):
            self.assertIn(marker,S)
    def test_integration_export_is_backup_first_and_isolated(self):
        f=S.split("Private Function MMF移管_統合複製経路(",1)[1].split("End Function",1)[0]
        for marker in ("original.SaveCopyAs backupPath", "fs.CopyFile backupPath, workPath, False", "MMF移管_統合保存出力(copied, joined)", "ReadOnly:=True", "MMF移管_統合保存照合(checkWs, joined)", "fs.MoveFile workPath, finalPath", "DriveType <> 2", "MMF移管_統合追記開始(previousHistory, previousSummary, joined, identity)"):
            self.assertIn(marker,f)
        self.assertEqual(f.count("Set app = MMF移管_統合専用Excel()"),2)
        self.assertLess(f.index("original.SaveCopyAs"),f.index("MMF移管_統合保存出力"))
        self.assertLess(f.index("MMF移管_統合保存照合"),f.index("fs.MoveFile"))
        self.assertNotIn("original.Save\n",f)
        g=S.split("Private Function MMF移管_統合専用Excel()",1)[1].split("End Function",1)[0]
        for marker in ("app.Hwnd = Application.Hwnd", "app.Workbooks.Count <> 0", "app.AutomationSecurity = 3", "app.EnableEvents = False"):
            self.assertIn(marker,g)
        self.assertIn("Call MMF移管_統合複製経路自己試験",S)
        self.assertIn("統合複製経路原本 FAIL",S)
        self.assertIn('"MMF_TransferExportCopy"',SEC)
    def test_integration_balance_continuity_gate(self):
        f=S.split("Private Sub MMF移管_統合連続照合(",1)[1].split("End Sub",1)[0]
        for marker in ("If Not boundary Or Not hasTransfer", "Call MMF移管_統合口座照合(sp, prevS)", "Call MMF移管_統合口座照合(gn, prevG)", "yen - removedJPY", "fx - removedFX", "q / CDbl(beforeAcct(0))", 'kind = "TRANSFER"'):
            self.assertIn(marker,f)
        for marker in (".Save", ".Range(", ".Cells(", ".Delete"):
            self.assertNotIn(marker,f)
        g=S.split("Private Function MMF移管_統合複製経路(",1)[1].split("End Function",1)[0]
        self.assertLess(g.index("MMF移管_統合連続照合(joined, CStr(identity(2)))"),g.index("original.SaveCopyAs"))
        self.assertIn("Call MMF移管_統合連続自己試験",S)
        for marker in ("統合連続損益拒否 FAIL", "統合連続移管拒否 FAIL", "統合連続別口座拒否 FAIL"):
            self.assertIn(marker,S)
    def test_integration_identity_and_opening_are_explicit(self):
        f=S.split("Private Function MMF移管_既存履歴投影(",1)[1].split("End Function",1)[0]
        self.assertIn('result.Add Array(day, 0#, "期首残高（初回取引前）", "", initialS, initialG), Before:=1',f)
        g=S.split("Private Function MMF移管_統合複製経路(",1)[1].split("End Function",1)[0]
        self.assertLess(g.index("MMF移管_統合識別検証(identity, joined)"),g.index("original.SaveCopyAs"))
        self.assertLess(g.index("MMF移管_統合識別出力(checkWs, identity)"),g.index("copied.Save"))
        self.assertLess(g.index("MMF移管_統合識別照合(checkWs, identity)"),g.index("fs.MoveFile"))
        self.assertIn('If ccy = "JPY" And fx <> yen Then GoTo Invalid',S)
        self.assertIn("統合連続期首欠落拒否 FAIL",S)
        self.assertIn("統合連続円建不整合拒否 FAIL",S)
    def test_integration_copy_contains_reconciled_account_summary(self):
        f=S.split("Private Sub MMF移管_統合まとめ出力(",1)[1].split("End Sub",1)[0]
        for marker in ("target Is ThisWorkbook", "既存統合まとめを上書きしません", "MMF移管_統合まとめ描画(ws, joined, identity)"):
            self.assertIn(marker,f)
        renderer = S.split("Private Sub MMF移管_統合まとめ描画(", 1)[1].split("\nEnd Sub", 1)[0]
        for marker in ("MMF移管_統合行出力(ws, joined)", "MMF移管_期間集約(joined, False)", "MMF移管_期間集約(joined, True)", "xlPortrait", "xlPaperA4", ".Protect Password"):
            self.assertIn(marker, renderer)
        g=S.split("Private Sub MMF移管_統合まとめ区画照合(",1)[1].split("End Sub",1)[0]
        self.assertIn("CDbl(gn(2)) / CDbl(gn(0))",g)
        self.assertIn("CDbl(sp(2)) + CDbl(gn(2))",g)
        h=S.split("Private Function MMF移管_統合複製経路(",1)[1].split("End Function",1)[0]
        self.assertLess(h.index("MMF移管_統合まとめ出力(copied, joined, identity)"),h.index("copied.Save"))
        self.assertLess(h.index("MMF移管_統合まとめ照合(checkWs, joined, identity)"),h.index("fs.MoveFile"))
        self.assertIn("MMF移管_統合複製構成照合(original, copied, addedSheets)",h)
        self.assertLess(h.index("MMF移管_統合口座保存(copied, checkWs, joined, identity)"), h.index("copied.Save"))
        self.assertLess(h.index("MMF移管_統合口座再照合(checkWs, restored, identity)"), h.index("fs.MoveFile"))
        for marker in ("統合まとめ全売却 FAIL", "統合まとめ年末 FAIL", "統合まとめ無取引月 FAIL", "統合まとめ混合単価拒否 FAIL"):
            self.assertIn(marker,S)

    def test_integrated_account_detail_is_protected_and_reconciled_on_open(self):
        saved = S.split("Public Function MMF移管_保存済統合候補(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertLess(saved.index("MMF移管_統合口座再照合(ws, expected, identity)"),
                        saved.index("Set MMF移管_保存済統合候補 = restored"))
        pair = S.split("Private Function MMF移管_統合口座組取得(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertIn("If IsEmpty(schema) Then", pair)
        self.assertIn("If Not generalView Is Nothing Or Not specificView Is Nothing Then GoTo Invalid", pair)
        self.assertIn("If generalView Is Nothing Or specificView Is Nothing Then GoTo Invalid", pair)
        for marker in ("統合一般口座の移管・売却 FAIL", "統合特定口座の移管・分離 FAIL",
                       "統合口座台帳の損益改変拒否 FAIL", "統合口座台帳の追加反映 FAIL",
                       "統合口座台帳の領域外改変拒否 FAIL", "統合口座台帳の注意書き改変拒否 FAIL"):
            self.assertIn(marker, S)

    def test_standard_summary_reads_only_the_revalidated_saved_rows(self):
        guard = S.split("Public Sub MMF移管_通常処理停止(", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertLess(guard.index("MMF移管_保存済統合候補(True)"), guard.index("If StrComp(code"))
        getter = S.split("Private Function MMF移管_保存範囲再計算(", 1)[1].split("\nEnd Function", 1)[0]
        for marker in ("savedCount - prior.Count", "MMF移管_繰越履歴選択", "MMF移管_追加入力候補(inputWs, approvedRows)"):
            self.assertIn(marker, getter)
        actions = A.split("Public Sub MMF口座_まとめ表更新()", 1)[1].split("Private", 1)[0]
        self.assertIn("MMF移管_標準まとめ取得", actions)
        self.assertIn("MMF口座_まとめ印刷用ブック(ws)", actions)
        self.assertIn("printBook.Close SaveChanges:=False", actions)
        for marker in ("未確認追加を含む保存範囲 FAIL", "未確認追加の確定拒否 FAIL", "保存範囲内の確認削除拒否 FAIL"):
            self.assertIn(marker, S)

    def test_existing_integrated_copy_accepts_only_validated_later_rows(self):
        boundary = S.split("Private Function MMF移管_統合追記開始(", 1)[1].split("\nEnd Function", 1)[0]
        for marker in ("MMF移管_統合保存読込(history, identity)", "MMF移管_統合まとめ照合(summary, stored, identity)",
                       "joined.Count <= stored.Count", "MMF移管_統合保存照合(history, prefix)", "CDbl(firstAdded(0)) <= CDbl(lastSaved(0))"):
            self.assertIn(marker, boundary)
        export = S.split("Private Function MMF移管_統合複製経路(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertLess(export.index("original.SaveCopyAs backupPath"), export.index("MMF移管_統合保存範囲出力(previousHistory, joined, appendAt)"))
        self.assertLess(export.index("MMF移管_統合まとめ描画(previousSummary, joined, identity)"), export.index("copied.Save"))
        self.assertNotIn(".Delete", export)
        for marker in ("統合追記重複拒否 FAIL", "統合追記以前の証跡改変拒否 FAIL", "統合追記複製 FAIL", "追加転記済み行保全 FAIL"):
            self.assertIn(marker, S)

    def test_integrated_print_is_scoped_and_rechecks_before_output(self):
        before_print = W.split("Private Sub Workbook_BeforePrint(", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertLess(before_print.index("Call MMF移管_通常処理停止"), before_print.index("If Not (ActiveWorkbook Is Me)"))
        route = S.split("Private Sub MMF移管_統合印刷実行(", 1)[1].split("\nEnd Sub", 1)[0]
        for marker in ("ActiveWindow.SelectedSheets.Count <> 1", "MMF移管_保存済統合候補(True)",
                       "printedBook.Worksheets(1).PrintPreview EnableChanges:=False", "printedBook.Worksheets(1).PrintOut", "printedBook.Close SaveChanges:=False"):
            self.assertIn(marker, route)
        self.assertLess(route.index("MMF移管_保存済統合候補(True)"), route.index("MMF移管_統合印刷用ブック"))
        preparation = S.split("Private Function MMF移管_統合印刷用ブック(", 1)[1].split("\nEnd Function", 1)[0]
        for marker in ("Workbooks.Add(xlWBATWorksheet)", "target.Offset(1, 0).Resize", 'Case 19: printed.Range("A1").Value2 = "月次残高"', "xlPaperA4", "xlPortrait",
                       "検証用・申告資料不可", "printedBook.Close SaveChanges:=False"):
            self.assertIn(marker, preparation)
        self.assertNotIn("target.Copy", preparation)
        for marker in ("統合印刷ボタン保護 FAIL", "統合月次印刷範囲 FAIL", "統合印刷専用ブック FAIL"):
            self.assertIn(marker, S)
    def test_integrated_print_uses_its_own_readable_portrait_layout(self):
        preparation = S.split("Private Function MMF移管_統合印刷用ブック(", 1)[1].split("\nEnd Function", 1)[0]
        for marker in (
            "printed.Columns(1).Width", ".Font.Size = 11", ".WrapText = True",
            ".ShrinkToFit = True", 'With printed.Range("F3:F"', ".LeftMargin",
            'printed.Rows("3:" & target.Rows.Count).AutoFit', '.PrintTitleRows = "$1:$2"',
        ):
            self.assertIn(marker, preparation)
        self.assertNotIn("target.Columns(col).ColumnWidth", preparation)

    def test_integration_readback_requires_source_comparison(self):
        f=S.split("Private Function MMF移管_統合保存読込(",1)[1].split("End Function",1)[0]
        for marker in ("HasFormula", "Not ws.Cells(r, c).Locked", "MMF移管_統合保存照合(ws, joined)", "MMF移管_統合識別検証(identity, joined)", "MMF移管_統合連続照合(joined, CStr(identity(2)))"):
            self.assertIn(marker,f)
        self.assertNotIn(".Save",f)
        self.assertNotIn(".Value2 =",f)

    def test_next_year_transfer_import_uses_verified_account_carry_before_writing(self):
        action = S.split("Private Sub MMF移管_追加原本操作(", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertLess(action.index("MMF移管_保存済統合候補()"), action.index("MMF移管_繰越取込残高"))
        self.assertLess(action.index("MMF移管_繰越取込残高"), action.index("MMF移管_追加原本経路"))
        path = S.split("Private Function MMF移管_追加原本経路(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertLess(path.index("MMF銘柄_移管翌年原本照合"), path.index("MMF移管_追加転記"))
        for marker in ("繰越残高と一致する翌年原本取込 FAIL", "翌年原本期首不一致の拒否 FAIL",
                       "取込対象の繰越取得費改変拒否 FAIL"):
            self.assertIn(marker, S)

    def test_repeat_source_comparison_is_read_only_and_detects_duplicate_evidence(self):
        route = S.split("Public Sub MMF移管_追加原本再照合()", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertLess(route.index("MMF移管_保存済統合候補(True, receiptDates)"), route.index("MMF移管_再照合原本読込"))
        match = S.split("Private Function MMF移管_追加原本履歴照合(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertIn("remaining.Remove proof", match)
        self.assertIn("CDbl(rec(11))", match)
        for token in (".Save", ".Value2 =", "MMF移管_追加転記"):
            self.assertNotIn(token, route + match)
        for marker in ("追加原本再照合の入力保全 FAIL", "追加原本再照合の金額変更拒否 FAIL",
                       "追加原本再照合の重複拒否 FAIL"):
            self.assertIn(marker, S)

    def test_repeated_native_import_rejects_overlapping_history_before_transferring(self):
        extraction = SEC.split("Public Function MMF銘柄_移管追加原本候補(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertLess(extraction.index("If rejectOverlap And day <= baseline"), extraction.index("If day > baseline Then"))
        self.assertIn('raw.Name & "!" & CStr(r)', extraction)
        path = S.split("Private Function MMF移管_追加原本経路(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertLess(path.index("baseline, firstRow > 11 Or scopeYear > 0)"), path.index("MMF移管_追加転記(ws, rows, firstRow)"))
        self.assertIn("追加原本重複期間の拒否 FAIL", S)
        g=S.split("Public Function MMF移管_保存済統合候補(",1)[1].split("End Function",1)[0]
        for marker in ("MMF移管_繰越統合履歴()", "MMF移管_統合保存読込(ws, identity)", "MMF移管_統合保存照合(ws, expected)", "MMF移管_統合まとめ照合"):
            self.assertIn(marker,g)
        self.assertIn('"MMF_TransferRevalidate"',SEC)
        for marker in ("保存再読込年末 FAIL", "保存再読込約定 FAIL", "保存再読込元証跡拒否 FAIL", "保存再読込数式拒否 FAIL"):
            self.assertIn(marker,S)

    def test_index_and_carry_consume_revalidated_saved_history(self):
        link = SEC.split("Public Sub MMF銘柄_リンク処理(", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertLess(link.index("MMF移管_統合まとめ表示先"), link.index("ws.Visible = xlSheetHidden"))
        self.assertLess(link.index("Set chosen = integrated"), link.index("chosen.Activate"))
        self.assertIn("If integrated Is Nothing Or (c < 6 And generalView Is Nothing) Then ws.Visible = xlSheetVisible", link)
        self.assertIn("generalView.Visible = xlSheetVisible", link)
        self.assertIn("specificView.Visible = xlSheetVisible", link)
        self.assertIn("Call MMF移管_統合まとめ表示時照合(activeWs)", W)
        on_activate = S.split("Public Sub MMF移管_統合まとめ表示時照合(", 1)[1].split("\nEnd Sub", 1)[0]
        self.assertLess(on_activate.index("MMF移管_保存済統合候補(True)"), on_activate.index("ws.Visible = xlSheetHidden"))
        resolve = S.split("Public Function MMF移管_統合まとめ表示先(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertLess(resolve.index("StrComp(journalCode, code"), resolve.index("MMF移管_保存済統合候補(True)"))
        self.assertLess(resolve.index("MMF移管_保存済統合候補(True)"), resolve.index("Set MMF移管_統合まとめ表示先 = summary"))
        for procedure, end in (("Public Function MMF移管_年末残高候補(", "Function"),
                               ("Public Sub MMF移管_繰越候補作成(", "Sub")):
            carry = S.split(procedure, 1)[1].split("\nEnd " + end, 1)[0]
            self.assertIn("Set result = MMF移管_保存済統合候補()", carry)
            self.assertIn("Set result = MMF移管_繰越統合履歴()", carry)
        for marker in ("統合まとめ欠落拒否 FAIL", "統合保存組取得 FAIL", "統合まとめ改名拒否 FAIL"):
            self.assertIn(marker, S)
    def test_append_summary_is_separate_and_protected(self):
        f=S.split("Public Sub MMF移管_追加まとめ候補作成()",1)[1].split("End Sub",1)[0]
        for token in ('MMF移管_追加入力候補(ThisWorkbook.Worksheets("移管後追加入力"))', 'out.Name = "移管追加まとめ候補"', "MMF移管_統合行出力", "MMF移管_期間集約", ".Protect Password", "既存候補を上書きしません"):
            self.assertIn(token,f)
        self.assertNotIn("ThisWorkbook.Save",f)
        self.assertIn('"MMF移管_追加まとめ候補作成"',SEC)
    def test_native_append_extraction_is_read_only_and_unconfirmed(self):
        f=SEC.split("Public Function MMF銘柄_移管追加原本候補(",1)[1].split("End Function",1)[0]
        for token in ("source.ReadOnly", "source.Date1904", "day > baseline", "kind, Empty, q", "HasFormula", "result.Count > 500"):
            self.assertIn(token,f)
        self.assertNotIn(".Save",f)
        self.assertNotIn(".Value2 =",f)
    def test_append_import_guards_and_button(self):
        f=S.split("Private Sub MMF移管_追加原本操作(",1)[1].split("End Sub",1)[0]
        for token in ('Application.GetOpenFilename', 'MMF移管_追加開始残高照合(ws, state)', 'MMF移管_保存済統合候補()', 'MMF移管_追加原本経路(ws, CStr(chosen)'):
            self.assertIn(token,f)
        path=S.split("Private Function MMF移管_追加原本経路(",1)[1].split("End Function",1)[0]
        for token in ('Application.AutomationSecurity = 3', 'Set sourceView = MMF原本_保護ビューで開く(path)', 'MMF原本_保護ビューを閉じる(sourceView)', 'Application.AutomationSecurity = oldSecurity', 'Application.EnableEvents = oldEvents', 'MMF移管_追加転記(ws, rows, firstRow)', 'If errNo <> 0 Then Err.Raise', '既存入力を上書きしません'):
            self.assertIn(token,path)
        self.assertNotIn("ThisWorkbook.Save",path)
        self.assertLess(path.index("MMF原本_保護ビューを閉じる(sourceView)"),path.index("MMF移管_追加転記(ws, rows, firstRow)"))
        fixture=S.split("Private Sub MMF移管_追加原本自己試験(",1)[1].split("\nEnd Sub",1)[0]
        for token in ('fixture.SaveAs', 'MMF移管_追加原本経路(ws, path', '追加原本抽出 FAIL', '追加原本売付 FAIL', '追加原本未確定 FAIL', '追加原本保全 FAIL', '追加原本数式拒否 FAIL', '追加原本失敗設定復元 FAIL', 'fs.DeleteFolder folder'):
            self.assertIn(token,fixture)
        self.assertIn("Call MMF移管_追加原本自己試験(ws)",S)

        h=S.split("Private Sub MMF移管_追加転記(",1)[1].split("End Sub",1)[0]
        for token in ('ws.Range("A" & firstRow & ":K" & lastRow).ClearContents', '口座・確認欄は未確定', 'MMF移管_数値(item(6), "円貨額")'):
            self.assertIn(token,h)
        self.assertIn("Call MMF移管_追加転記自己試験(ws)",S)
        self.assertNotIn("ThisWorkbook.Save",f)
        self.assertIn('"MMF_TransferAppendImport", ix.Range("AP2:AR2"), "追加原本取込", "MMF移管_追加原本取込"',SEC)
        g=S.split("Private Sub MMF移管_追加開始残高照合(",1)[1].split("End Sub",1)[0]
        self.assertIn("balance = state(r - 2)",g)
        self.assertIn("HasFormula Or Not",g)
        self.assertIn("CDbl(balance(c - 2))",g)

    def test_append_native_macro_enabled_workbook(self):
        path = S.split("Private Function MMF移管_追加原本経路(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertIn("MMF原本_保護ビューで開く(path)", path)
        source_open = (ROOT / "source/standard/ModuleMMFInput.bas").read_text(encoding="utf-8")
        self.assertIn('Case "xlsm": expectedFormat = xlOpenXMLWorkbookMacroEnabled', source_open)
        self.assertIn("book.FileFormat <> expectedFormat", source_open)
        self.assertIn("book.Excel4MacroSheets.Count > 0 Or book.Excel4IntlMacroSheets.Count > 0", source_open)
        self.assertIn("If Not book.ReadOnly Then", source_open)
        self.assertNotIn("view.Edit", source_open)
        fixture_check = S.split("Public Function MMFTransferMacroEnabledImportTest(", 1)[1].split("\nEnd Function", 1)[0]
        self.assertIn('MMF移管_追加原本経路(dest, fixturePath, "SYNTH|USD", 45002#)', fixture_check)
        self.assertIn("Application.AutomationSecurity <> 2 Or Not Application.EnableEvents", fixture_check)
        smoke = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
        self.assertIn("Private Sub Workbook_Open()", smoke)
        self.assertIn("sourceFixture.HasVBProject", smoke)
        self.assertLess(smoke.index("$sourceFixture.SaveAs($fixturePath, 52)"), smoke.index("$excel.Run($macroEnabledImport, $fixturePath, $legacyMacroPath)"))
        self.assertIn("Read-only xlsm fixture changed", smoke)
        self.assertIn("rejected <> MMF原本_旧マクロエラー", fixture_check)
        self.assertIn("TRANSFER_EXCEL4_REJECTED=PASS", smoke)

    def test_append_input_button_is_registered(self):
        self.assertIn('Call MMF銘柄_確認ボタン(ix, "MMF_TransferAppendInput", ix.Range("AJ2:AL2"), "移管後追加入力", "MMF移管_追加入力作成")',SEC)
    def test_append_input_sheet_is_protected_and_separate(self):
        f=S.split("Public Sub MMF移管_追加入力作成()",1)[1].split("End Sub",1)[0]
        for token in ("MMF移管_統合残高候補()", 'out.Name = "移管後追加入力"', '.Range("A11:I510").Locked = False', 'Formula1:="買付,売付"', ".Protect Password", "既存入力表を上書きしません"):
            self.assertIn(token,f)
        self.assertNotIn("ThisWorkbook.Save",f)
    def test_append_input_adapter_preserves_original_transfer_requirement(self):
        self.assertIn("Optional ByVal requireTransfer As Boolean = True",S)
        self.assertIn("If requireTransfer And Not hasTransfer Then Err.Raise",S)
        f=S.split("Public Function MMF移管_追加入力候補(",1)[1].split("End Function",1)[0]
        for token in ("inputWs.ProtectContents", "MMF移管_統合残高候補()", "MMF移管_入力イベント(inputWs, CDbl(state(4)), False, approvedRows)", "MMF移管_追加統合候補(ev)"):
            self.assertIn(token,f)
        self.assertNotIn(".Save",f)
    def test_append_duplicate_evidence_and_stop_guard(self):
        f=S.split("Private Function MMF移管_追加試算(",1)[1].split("End Function",1)[0]
        for token in ("seen.Exists(key)", "seen.Add key, True", "Trim$(CStr(ev(7)))", "追加取引の重複候補"):
            self.assertIn(token,f)
        self.assertIn("追加同一証跡拒否 FAIL",S)
        self.assertIn("追加別証跡同額拒否 FAIL",S)
        self.assertIn("追加異条件取引 FAIL",S)
        self.assertIn("追加別口座取引 FAIL",S)
        self.assertIn("economicSeen.Exists(economicKey)",f)
        self.assertIn("economicSeen.Add economicKey, tradeId",f)
        key_line=next(line for line in f.splitlines() if "economicKey =" in line)
        for field in (0,2,3,4,5,6):
            self.assertIn(f"ev({field})",key_line)
        self.assertNotIn("ev(1)",key_line)
        self.assertNotIn("evidence",key_line)
        self.assertLess(f.index("economicSeen.Exists(economicKey)"),f.index("Set MMF移管_追加試算 ="))
        g=S.split("Public Function MMF移管_履歴候補あり(",1)[1].split("End Function",1)[0]
        for name in ("移管後追加入力", "移管追加まとめ候補"):
            self.assertIn('ws.Name = "'+name+'"',g)
            self.assertIn('= "'+name+'（未反映・申告資料不可）"',g)
    def test_confirmed_distinct_broker_ids(self):
        f=S.split("Private Function MMF移管_追加試算(",1)[1].split("End Function",1)[0]
        for token in ("ids.Exists(idKey)", 'tradeId = "" Or CStr(economicSeen(economicKey)) = ""', "normalized.Add Array", "MMF移管_約定ID(ev(8))"):
            self.assertIn(token,f)
        for token in ("追加約定ID別取引 FAIL", "追加同一ID拒否 FAIL", "追加日付表記違いID拒否 FAIL", "追加片側ID拒否 FAIL", "追加不正ID拒否 FAIL", "追加ID実セル FAIL"):
            self.assertIn(token,S)
        self.assertIn("Call MMF移管_追加ID入力自己試験(ws)",S)
        self.assertIn('idKey = CStr(MMF移管_数値(ev(0), "追加取引日"))',f)
        self.assertIn('約定ID（任意）',S)
        self.assertIn('inputCols = 11',S)
        self.assertIn('CountA(ws.Range("A11:J510"))',S)
    def test_append_candidate_rejects_overlapping_dates(self):
        f=S.split("Public Function MMF移管_追加取引候補(",1)[1].split("End Function",1)[0]
        self.assertIn("state = MMF移管_統合残高候補()",f)
        self.assertIn("MMF移管_追加試算(state(5), state(6)",f)
        g=S.split("Private Function MMF移管_追加試算(",1)[1].split("End Function",1)[0]
        self.assertIn('MMF移管_数値(ev(0), "追加取引日") <= lastDay',g)
        self.assertIn("MMF移管_時系列試算(specific, general, normalized, ccy)",g)
        for token in (".Save", ".Delete", ".Value2 =", ".Unprotect"):
            self.assertNotIn(token,f+g)
    def test_integration_projection_is_read_only_and_revalidated(self):
        f=S.split("Public Function MMF移管_統合残高候補()",1)[1].split("End Function",1)[0]
        for token in ("MMF移管_履歴検証(journal", "If result.Count = 0 Then Err.Raise", "rec = result(result.Count)", "Array(code, label, ccy, baseline, rec(0), rec(4), rec(5), rec(8))"):
            self.assertIn(token,f)
        for token in (".Save", ".Delete", ".Value2 =", ".Unprotect", ".Add(", "EnableEvents"):
            self.assertNotIn(token,f)
    def test_unified_history_candidate_is_read_only(self):
        f=S.split("Public Function MMF移管_統合履歴候補()",1)[1].split("End Function",1)[0]
        for token in ("MMF移管_履歴検証(journal", "MMF移管_登録口座取得", "MMF移管_既存履歴投影", "MMF移管_履歴連結(prior, result, baseline, openingS, openingG)"):
            self.assertIn(token,f)
        for token in (".Save", ".Delete", ".Value2 =", ".Unprotect", "EnableEvents"):
            self.assertNotIn(token,f)
    def test_transfer_summary_projection_uses_existing_row_builder(self):
        f=A.split("Public Function MMF口座_移管残高行(",1)[1].split("End Function",1)[0]
        self.assertIn("MMF口座_行追加(records",f)
        self.assertIn("CDbl(specific(2)) + CDbl(general(2)), CDbl(general(2)), -1#, True",f)
        self.assertIn("summaryRow(6) <> 120#",S)
        self.assertIn('summaryRow(6) <> ""',S)
    def test_transfer_summary_candidate_is_separate_and_guarded(self):
        f=S.split("Public Sub MMF移管_まとめ候補作成()",1)[1].split("End Sub",1)[0]
        for token in ("Set joined = MMF移管_統合履歴候補()", "MMF移管_統合行出力", "既存候補を上書きしません", ".Protect Password", "If Not out Is Nothing Then out.Delete"):
            self.assertIn(token,f)
        self.assertNotIn("ThisWorkbook.Save",f)
        self.assertIn('ws.Name = "移管まとめ候補"',S)
    def test_transfer_summary_cell_output(self):
        f=S.split("Private Sub MMF移管_まとめ行出力(",1)[1].split("End Sub",1)[0]
        for token in ("MMF口座_移管残高行", ".Cells(r, i).Value = rowData(i)", "For Each rec In result"):
            self.assertIn(token,f)
        self.assertIn("Call MMF移管_まとめ出力自己試験(result)",S)
        self.assertIn('ws.Range("F10").Value2 <> 120#',S)
    def test_transfer_summary_button(self):
        f=SEC.split("Public Sub MMF銘柄_起動時設定()",1)[1].split("End Sub",1)[0]
        self.assertIn('MMF銘柄_確認ボタン(ix, "MMF_TransferSummary", ix.Range("AG2:AI2"), "移管まとめ候補", "MMF移管_まとめ候補作成")',f)
    def test_reference_rollover(self):
        general=(D(180),D(540),D(55200))
        specific=(D(30),D(90),D(10800))
        basis=general[2]*D(30)/general[0]
        carried=(general[0]-30,general[2]-basis)
        self.assertEqual(carried,(D(150),D(46000)))
        self.assertEqual(carried[1]+specific[2],D(56800))
        self.assertEqual(D(12000)-basis,D(2800))
if __name__=="__main__":
    unittest.main()
