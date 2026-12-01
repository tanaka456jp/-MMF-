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

    def test_only_copy_can_be_written(self):
        self.assertIn("ThisWorkbook.SaveCopyAs partialPath",E)
        self.assertIn("If copyBook Is ThisWorkbook Then",E)
        self.assertIn("Set target = copyBook.Worksheets(destName)",E)
        self.assertIn("copied.Range(srcAddr).Copy Destination:=target.Range(srcAddr)",E)
        self.assertIn("Not (target.Parent Is copyBook)",E)
        self.assertNotIn("ThisWorkbook.Save\n",E)
        self.assertNotIn("ThisWorkbook.SaveAs",E)

    def test_readback_and_no_overwrite(self):
        self.assertIn("Application.AutomationSecurity = 3",E)
        self.assertIn("Application.CalculateBeforeSave = False",E)
        self.assertIn("copyBook.Save",E)
        self.assertIn("ReadOnly:=True",E)
        self.assertIn("src.Range(srcAddr).FormulaR1C1, target.Range(srcAddr).FormulaR1C1",E)
        self.assertIn('If sh.Name Like "MMF_TMP_*" Then Err.Raise',E)
        self.assertIn("fs.MoveFile partialPath, finalPath",E)
        self.assertLess(E.index("ReadOnly:=True"),E.index("fs.MoveFile partialPath, finalPath"))
        self.assertIn("申告資料・正式台帳として使用禁止",E)

    def test_macro_caller_activated_before_copy_close(self):
        self.assertEqual(E.count('If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 984, , "元ブックの終了は禁止です。"'), 2)
        normal = E.split("Failed:", 1)[0]
        self.assertEqual(normal.count("ThisWorkbook.Activate"), 2)
        for part in normal.split("copyBook.Close SaveChanges:=False")[:-1]:
            self.assertIn("ThisWorkbook.Activate", part)
        cleanup = E.split("Failed:", 1)[1]
        self.assertLess(cleanup.index("If Not (copyBook Is ThisWorkbook) Then"), cleanup.index("ThisWorkbook.Activate"))
        self.assertLess(cleanup.index("ThisWorkbook.Activate"), cleanup.index("copyBook.Close SaveChanges:=False"))

    def test_copy_checkpoints_are_ordered_and_keep_original_error(self):
        labels = ("copy_preflight", "copy_plan", "copy_save_as", "copy_open_write",
                  "copy_apply", "copy_range", "copy_compare", "copy_remove_temp",
                  "copy_remove_candidate", "copy_warning", "copy_save", "copy_close_write",
                  "copy_open_read", "copy_verify_read", "copy_close_read", "copy_publish", "copy_restore")
        offsets = [E.index('mSmokeStage = "' + label + '"') for label in labels]
        self.assertEqual(offsets, sorted(offsets))
        self.assertIn("If mSmokeDiagnostic Then mSmokeOriginalError = Err.Number", E)
        self.assertIn('mSmokeStage = "copy_returned"', T)

if __name__ == "__main__":
    unittest.main()
