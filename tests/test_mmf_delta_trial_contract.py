"""Append-only trial contracts and independent quantity examples; not Excel execution."""
from pathlib import Path
import unittest
from decimal import Decimal as D
SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
TRIAL = SRC.split("Private Sub MMF銘柄_差分試算本体(", 1)[1].split("End Sub", 1)[0]
STATE = SRC.split("Private Function MMF銘柄_差分試算残高(", 1)[1].split("End Function", 1)[0]

def simulate(qty, yen, events):
    qty, yen = D(qty), D(yen)
    for buy, sell, amount in events:
        if (buy > 0) == (sell > 0) or sell > qty:
            raise ValueError("invalid trade")
        if buy:
            qty += buy
            yen += amount
        else:
            yen -= yen * D(sell) / qty
            qty -= sell
    return qty, yen

class TrialContracts(unittest.TestCase):
    def test_independent_moving_average_and_full_disposal(self):
        self.assertEqual(simulate(100, 15000, [(100, 0, 17000), (0, 50, 10000)]), (150, 24000))
        self.assertEqual(simulate(100, 15000, [(0, 100, 20000)]), (0, 0))
        with self.assertRaises(ValueError):
            simulate(100, 15000, [(0, 101, 20000)])

    def test_only_append_to_known_account_after_cutoff(self):
        for marker in ("checked = MMF銘柄_差分既存照合()", "If Not ledgers.Exists(key)", "dayNo <= cutoff",
                       "dayNo <= MMF銘柄_無取引基準日(ws)", "追加候補の日付順が不正",
                       "追加候補の確認入力が未完了", "要確認明細が残っています"):
            self.assertIn(marker, TRIAL)

    def test_rebuild_and_compare_history(self):
        self.assertIn("MMF銘柄_作成台帳(template, tmpName, label, ccy, rows, created, opening)", TRIAL)
        self.assertIn('historical = ws.Range("K12:Y" & oldLast).Value2', TRIAL)
        self.assertIn("MMF銘柄_差分計算一致(historical", TRIAL)
        self.assertIn("Abs(qty - CDbl(current(0))) > 0.000001", TRIAL)
        self.assertIn("qty = 0# And (fx <> 0# Or yen <> 0#)", STATE)
        self.assertIn("added.Count > MAX_TRADES", TRIAL)

    def test_no_formal_write_and_cleanup(self):
        self.assertIn("If Not MMF銘柄_シート(reportName) Is Nothing", TRIAL)
        self.assertLess(TRIAL.index("trial.Delete"), TRIAL.index("Set out = ThisWorkbook.Worksheets.Add"))
        self.assertIn("For Each trial In created", TRIAL)
        self.assertIn("If cleanupFailed Then", TRIAL)
        self.assertIn("Application.Calculation = oldCalculation", TRIAL)
        self.assertIn("Application.EnableEvents = oldEvents", TRIAL)
        self.assertNotIn("ThisWorkbook.Save", TRIAL)
        self.assertNotIn("ws.Range(\"A12", TRIAL)
        self.assertIn("円貨簿価の外部照合・正式反映は未実施", TRIAL)

    def test_original_balance_evidence_is_required(self):
        gate = SRC.split("Private Function MMF銘柄_差分証跡読込(", 1)[1].split("End Function", 1)[0]
        self.assertIn('candidate.Range("Y2").Value2) <> 0#', gate)
        self.assertIn("last <> 4 + names.Count", gate)
        self.assertIn("Not names.Exists(code) Or result.Exists(code)", gate)
        self.assertIn("Abs(baseQty - CDbl(openingTotals(code)))", gate)
        self.assertIn("candidate.Cells(r, c).HasFormula Or Not candidate.Cells(r, c).Locked", gate)
        self.assertIn("MMF銘柄_差分原本末(balance, raw.Name, ccy)", SRC)
        self.assertIn("Set snapshots = MMF銘柄_差分証跡読込(candidate, names, currencies, openingTotals)", TRIAL)

    def test_both_accounts_and_unchanged_securities_reconciled(self):
        self.assertIn("finalStates.Add key, MMF銘柄_差分試算残高(ws, oldLast)", TRIAL)
        self.assertIn("finalStates(k) = current", TRIAL)
        self.assertIn('genState = finalStates(code & Chr$(30) & "一般口座")', TRIAL)
        self.assertIn('specState = finalStates(code & Chr$(30) & "特定口座")', TRIAL)
        self.assertIn("For Each k In names.Keys", TRIAL)
        self.assertIn("CDbl(evidence(0)) < CDbl(coverageDates(code))", TRIAL)
        self.assertIn("Abs(combinedQty - CDbl(evidence(1))) > 0.000001", TRIAL)
        self.assertLess(TRIAL.index("Abs(combinedQty - CDbl(evidence(1)))"), TRIAL.index("Set out = ThisWorkbook.Worksheets.Add"))
        self.assertIn("全銘柄・原本期末数量照合", TRIAL)

    def test_independent_combined_balance_examples(self):
        general = simulate(100, 15000, [(50, 0, 8000)])
        specific = (D(200), D(30000))
        self.assertEqual(general[0] + specific[0], D(350))
        self.assertNotEqual(general[0] + specific[0], D(150))
        self.assertNotEqual(general[0] + specific[0], D(351))
        self.assertEqual(general[1] / general[0], D(23000) / D(150))

    def test_backup_preparation_reruns_trial(self):
        self.assertIn("Call MMF銘柄_差分試算本体(False)", SRC)
        self.assertIn("Call MMF銘柄_差分試算本体(True)", SRC)
        self.assertIn('IIf(prepareBackup, "差分反映前再試算", "差分追加試算")', TRIAL)
        self.assertIn("vbDefaultButton2", TRIAL)
        self.assertIn("msoFileDialogFolderPicker", TRIAL)
        self.assertLess(TRIAL.index("checked = MMF銘柄_差分既存照合()"), TRIAL.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"))
        self.assertLess(TRIAL.index("Abs(combinedQty - CDbl(evidence(1)))"), TRIAL.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"))
        self.assertLess(TRIAL.index("trial.Delete"), TRIAL.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"))
        self.assertLess(TRIAL.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"), TRIAL.index("Set out = ThisWorkbook.Worksheets.Add"))
        self.assertIn("正式反映時に再検証と新規バックアップが必要", TRIAL)

    def test_backup_local_new_folder_and_reopen(self):
        backup = SRC.split("Private Sub MMF銘柄_差分バックアップ(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("drive.DriveType <> 2", backup)
        self.assertIn("fs.CreateFolder(targetFolder)", backup)
        self.assertIn("If fs.FileExists(backupPath) Then Err.Raise", backup)
        self.assertIn("ThisWorkbook.SaveCopyAs backupPath", backup)
        self.assertIn("fs.GetFile(backupPath).Size <= 0", backup)
        self.assertIn("Application.AutomationSecurity = 3", backup)
        self.assertIn("UpdateLinks:=0, ReadOnly:=True", backup)
        self.assertIn("copyBook.Worksheets.Count <> ThisWorkbook.Worksheets.Count", backup)
        self.assertIn("copyBook.Close SaveChanges:=False", backup)
        self.assertIn("Application.AutomationSecurity = oldSecurity", backup)
        self.assertNotIn("ThisWorkbook.SaveAs", backup)
        self.assertNotIn("Kill ", backup)
        self.assertIn("バックアップ候補は削除しません", TRIAL)

    def test_general_only_unit(self):
        self.assertIn('If acct = "一般口座" And CDbl(current(0)) > 0#', TRIAL)
        self.assertIn("CDbl(current(2)) / CDbl(current(0))", TRIAL)
        self.assertIn('result = Array(', TRIAL)
        self.assertIn('"MMF_DeltaTrial"', SRC)

if __name__ == "__main__":
    unittest.main()
