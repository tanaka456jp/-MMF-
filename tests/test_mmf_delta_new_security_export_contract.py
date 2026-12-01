"""New-security copy-only registration; static source contracts."""
from pathlib import Path
import unittest
S=(Path(__file__).resolve().parents[1]/"source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
T=S.split("Private Function MMF銘柄_新規差分試算本体()",1)[1].split("End Function",1)[0]
E=S.split("Private Sub MMF銘柄_新規反映複製(",1)[1].split("End Sub",1)[0]
G=S.split("Private Sub MMF銘柄_新規反映既存確認(",1)[1].split("End Sub",1)[0]
class NewSecurityExport(unittest.TestCase):
    def test_back_up_and_reuse_history(self):
        self.assertLess(T.index("MMF銘柄_差分バックアップ(mNewExportFolder"),T.index("MMF銘柄_作成台帳(template"))
        self.assertLess(T.index("historyCount = MMF銘柄_差分履歴検証"),T.index("Call MMF銘柄_新規反映複製"))
        self.assertLess(T.index("Call MMF銘柄_新規反映複製"),T.index("MMF銘柄_差分保全照合(roster, contents)"))
    def test_existing_history_and_scope_validation(self):
        self.assertIn("If scopeYear <> 0 Then",T)
        self.assertIn("既存銘柄の訂正・重複候補は対象外",G)
        self.assertIn("expectedMatches = MMF銘柄_差分既存照合()",G)
        self.assertIn("matches <> expectedMatches",G)
        self.assertIn("candidate.Cells(evidenceRow, 32).Value2, openingQty",G)
        self.assertIn("candidate.Cells(er, 29).Value2, total",S)
    def test_copy_only_registry_opening_history(self):
        for token in ("ThisWorkbook.SaveCopyAs partialPath","If copyBook Is ThisWorkbook Then","registry.Parent Is copyBook","opening.Parent Is copyBook","history.Parent Is copyBook","target.Name = CStr(k)","registry.Hyperlinks.Add","0#, 0#, 0#, \"確認済\", 0#","history.Protect Password","opening.Protect Password"):
            self.assertIn(token,E)
        self.assertNotIn("ThisWorkbook.SaveAs",E)
        self.assertNotIn("review.Unprotect",E)
        self.assertNotIn("openingWs.Unprotect",E)
    def test_readback_before_final_name(self):
        self.assertIn("copyExcel.AutomationSecurity = 3",E)
        self.assertIn("ReadOnly:=True",E)
        self.assertIn("MMF銘柄_差分保全配列(src.Range(addr).FormulaR1C1",E)
        self.assertIn("MMF銘柄_差分セル照合(registry.Cells(idx, 1)",E)
        self.assertIn("MMF銘柄_差分セル照合(opening.Cells(opRow, 10), Empty)",E)
        self.assertLess(E.index("ReadOnly:=True"),E.index("fs.MoveFile partialPath, finalPath"))
        self.assertIn("検証専用：申告資料・正式台帳として使用禁止",E)
    def test_isolated_excel_lifecycle(self):
        for token in ('Set copyExcel = CreateObject("Excel.Application")', 'If copyExcel Is Application Then', 'copyExcel.Hwnd = Application.Hwnd Or copyExcel.Workbooks.Count <> 0', 'copyExcel.EnableEvents = False', 'copyExcel.DisplayAlerts = False', 'copyExcel.CalculateBeforeSave = False', 'copyBook.ProtectStructure'):
            self.assertIn(token,E)
        self.assertEqual(E.count("copyExcel.Workbooks.Open"),2)
        self.assertNotIn("Application.Workbooks.Open",E)
        self.assertNotIn("Application.AutomationSecurity =",E)
        self.assertLess(E.index("copyExcel.CutCopyMode = False"),E.index("target.Delete"))
        normal,cleanup=E.split("Failed:",1)
        self.assertLess(normal.index("copyExcel.Quit"),normal.index("fs.MoveFile"))
        self.assertIn("If ownedExcel Then",cleanup)
        self.assertIn("Not (copyBook Is ThisWorkbook) And (copyBook.Application Is copyExcel)",cleanup)
        self.assertIn("copyExcel.Quit",cleanup)
if __name__=="__main__":
    unittest.main()
