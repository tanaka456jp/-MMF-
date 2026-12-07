"""Separate-workbook staging: source contracts only; Excel acceptance is separate."""
from pathlib import Path
import unittest
S = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
T = S.split("Private Sub MMF銘柄_差分試算本体(",1)[1].split("End Sub",1)[0]
E = S.split("Private Sub MMF銘柄_差分複製出力(",1)[1].split("End Sub",1)[0]

class DeltaExportContracts(unittest.TestCase):
    def test_backup_before_staging_and_export_after_checks(self):
        self.assertIn("If exportCopy Then",T)
        self.assertLess(T.index("Call MMF銘柄_差分バックアップ"),T.index("MMF銘柄_作成台帳(template"))
        self.assertLess(T.index("summaryCount = MMF銘柄_差分まとめ検証"),T.index("Call MMF銘柄_差分複製出力"))
        self.assertLess(T.index("Call MMF銘柄_差分複製出力"),T.index("trial.Delete"))
        self.assertIn("prepareBackup Or injectStage <> 0",T)

    def test_shared_plan_and_isolated_in_book_rehearsal(self):
        plan = S.split("Private Function MMF銘柄_差分反映計画(", 1)[1].split("End Function", 1)[0]
        rehearsal = S.split("Private Sub MMF銘柄_正式反映計画試験(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("Set plan = MMF銘柄_差分反映計画(ix, review, ledgers, appendedLedgers)", E)
        self.assertIn("Set plan = MMF銘柄_差分反映計画(ix, review, ledgers, appendedLedgers)", rehearsal)
        self.assertIn('plan.Add original.Name', plan)
        self.assertIn('plan.Add review.Name', plan)
        self.assertIn('If exportCopy And mSmokeMode And ThisWorkbook.Name = "smoke.xlsm" Then', T)
        self.assertIn('Not mSmokeMode Or ThisWorkbook.ReadOnly', rehearsal)
        self.assertIn('Not fs.FileExists(backupPath)', rehearsal)
        self.assertLess(rehearsal.index('saved.Add CStr(k)'), rehearsal.index('started = True'))
        self.assertLess(rehearsal.index('started = True'), rehearsal.index('src.Range(addr).Copy Destination:=target.Range(addr)'))
        self.assertIn('MMF銘柄_差分既存照合() <> expectedCount', rehearsal)
        self.assertIn('Call MMF銘柄_差分まとめ行照合(gen, spec, summary)', rehearsal)
        restore = S.split("Private Sub MMF銘柄_正式反映範囲復元(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('snap.Range(addr).Copy Destination:=target.Range(addr)', restore)
        self.assertIn('Not mSmokeMode Or ThisWorkbook.Name <> "smoke.xlsm"', restore)
        self.assertIn('MMF銘柄_差分既存照合() <> initialCount', rehearsal)
        self.assertIn('If restoreError Then', rehearsal)
        self.assertIn('mSmokeOriginalError = restoreCode', rehearsal)
        rollback = rehearsal.split("Restore:", 1)[1]
        self.assertLess(rollback.index('Call MMF銘柄_正式反映範囲復元'), rollback.index('Application.Calculate'))
        self.assertLess(rollback.index('Application.Calculate'), rollback.index('Call MMF銘柄_差分保全配列(old(7)'))
        self.assertIn('"inbook_restore_formula_" & CStr(rec(2))', rollback)
        self.assertIn('"inbook_restore_value_" & CStr(rec(2))', rollback)
        self.assertNotIn('On Error Resume Next', restore)
        self.assertNotIn('ThisWorkbook.Save', rehearsal)

    def test_only_copy_can_be_written(self):
        self.assertIn("ThisWorkbook.SaveCopyAs partialPath",E)
        self.assertIn("If copyBook Is ThisWorkbook Then",E)
        self.assertIn("Set target = copyBook.Worksheets(destName)",E)
        self.assertIn("copied.Range(srcAddr).Copy Destination:=target.Range(srcAddr)",E)
        self.assertIn("Not (target.Parent Is copyBook)",E)
        self.assertNotIn("ThisWorkbook.Save\n",E)
        self.assertNotIn("ThisWorkbook.SaveAs",E)

    def test_readback_and_no_overwrite(self):
        self.assertIn("copyExcel.AutomationSecurity = 3",E)
        self.assertIn("copyExcel.CalculateBeforeSave = False",E)
        self.assertIn("copyBook.Save",E)
        self.assertIn("ReadOnly:=True",E)
        self.assertIn("src.Range(srcAddr).FormulaR1C1, target.Range(srcAddr).FormulaR1C1",E)
        self.assertIn('If sh.Name Like "MMF_TMP_*" Then Err.Raise',E)
        self.assertIn("fs.MoveFile partialPath, finalPath",E)
        self.assertLess(E.index("ReadOnly:=True"),E.index("fs.MoveFile partialPath, finalPath"))
        self.assertIn("申告資料・正式台帳として使用禁止",E)

    def test_copy_uses_owned_separate_excel_with_macros_disabled(self):
        self.assertIn('Set copyExcel = CreateObject("Excel.Application")', E)
        self.assertIn("If copyExcel Is Application Then Err.Raise", E)
        self.assertIn("copyExcel.Hwnd = Application.Hwnd Or copyExcel.Workbooks.Count <> 0", E)
        self.assertLess(E.index("copyExcel.Workbooks.Count <> 0"), E.index("ownedExcel = True"))
        self.assertLess(E.index("ownedExcel = True"), E.index("copyExcel.AutomationSecurity = 3"))
        self.assertLess(E.index("copyExcel.AutomationSecurity = 3"), E.index("copyExcel.Workbooks.Open"))
        self.assertEqual(E.count("copyExcel.Workbooks.Open"), 2)
        self.assertNotIn("Application.Workbooks.Open", E)
        self.assertNotIn("Application.AutomationSecurity =", E)
        self.assertNotIn("Application.Quit", E)
        self.assertIn("copyExcel.EnableEvents = False", E)
        self.assertIn("copyExcel.DisplayAlerts = False", E)

    def test_owned_excel_closed_before_publish_and_on_failure(self):
        normal, cleanup = E.split("Failed:", 1)
        self.assertIn("MMF銘柄_保存済み書込Excel終了(copyBook, copyExcel)", normal)
        self.assertEqual(normal.count('CreateObject("Excel.Application")'), 2)
        self.assertLess(normal.index("MMF銘柄_保存済み書込Excel終了"), normal.index("copy_open_read"))
        self.assertLess(normal.rindex("copyBook.Close SaveChanges:=False"), normal.index("copyExcel.Quit"))
        close = S.split("Public Sub MMF銘柄_保存済み書込Excel終了(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("copyBook.ReadOnly", close)
        self.assertIn("WaitForSingleObject(processHandle, 30000) = WAIT_PROCESS_EXIT", close)
        self.assertLess(close.index("copyBook.Close SaveChanges:=False"), close.index("copyExcel.Quit"))
        fault = close.index("If errNo = RPC_CALL_FAILED Or errNo = RPC_OBJECT_DISCONNECTED")
        self.assertLess(fault, close.index("WaitForSingleObject(processHandle"))
        self.assertLess(normal.index("copyBook.Save"), normal.index("MMF銘柄_保存済み書込Excel終了"))
        self.assertLess(normal.index("copyExcel.Quit"), normal.index("fs.MoveFile partialPath, finalPath"))
        self.assertLess(cleanup.index("If ownedExcel Then"), cleanup.index("copyExcel.Quit"))
        self.assertIn("Not (copyBook Is ThisWorkbook) And (copyBook.Application Is copyExcel)", cleanup)

    def test_copy_sheet_delete_is_guarded_and_traced(self):
        self.assertLess(E.index("copyExcel.CutCopyMode = False"), E.index("target.Delete"))
        self.assertLess(E.index("copyBook.ProtectStructure"), E.index("target.Delete"))
        self.assertLess(E.index('Not target.Name Like "MMF_TMP_*"'), E.index("target.Delete"))
        self.assertLess(E.index('mSmokeStage = "copy_delete_temp"'), E.index("target.Delete"))
        self.assertLess(E.index("target.Delete"), E.index('mSmokeStage = "copy_deleted_temp"'))

    def test_copy_checkpoints_are_ordered_and_keep_original_error(self):
        labels = ("copy_preflight", "copy_plan", "copy_save_as", "copy_new_instance", "copy_open_write",
                  "copy_apply", "copy_range", "copy_compare", "copy_remove_temp",
                  "copy_clear_clipboard", "copy_activate_index", "copy_lookup_temp", "copy_delete_temp", "copy_deleted_temp",
                  "copy_remove_candidate", "copy_warning", "copy_save", "copy_close_write",
                  "copy_open_read", "copy_verify_read", "copy_close_read", "copy_shutdown", "copy_publish", "copy_restore")
        offsets = [E.index('mSmokeStage = "' + label + '"') for label in labels]
        self.assertEqual(offsets, sorted(offsets))
        self.assertIn("If mSmokeDiagnostic Then mSmokeOriginalError = Err.Number", E)
        self.assertIn('mSmokeStage = "copy_returned"', T)

if __name__ == "__main__":
    unittest.main()
