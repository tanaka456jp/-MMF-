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

if __name__ == "__main__":
    unittest.main()
