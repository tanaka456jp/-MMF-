"""Static contracts for stale summary diagnostics and account identity.
Native Excel execution remains a separate gate.
"""
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ACCOUNTS = (ROOT / "source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8")
WB = (ROOT / "source/document/ThisWorkbook.cls").read_text(encoding="utf-8")
ROWOPS = (ROOT / "source/standard/ModuleMMFRowOps.bas").read_text(encoding="utf-8")
PRINT = (ROOT / "source/standard/ModuleMMFPrint.bas").read_text(encoding="utf-8")


class SummarySafetyTests(unittest.TestCase):
    def test_missing_formulas_and_errors_stop_summary(self):
        for col in ("K", "T", "V"):
            self.assertIn(f'Not sourceWs.Cells(rowNo, "{col}").HasFormula', ACCOUNTS)
        self.assertIn('If IsError(v) Then GoTo InvalidTransaction', ACCOUNTS)
        self.assertIn('If CDbl(sourceWs.Cells(rowNo, "V").Value2) < 0# Then GoTo InvalidTransaction', ACCOUNTS)
        self.assertIn('"： " & invalidReason', ACCOUNTS)

    def test_quantity_continuity_checked_per_account_before_output(self):
        self.assertIn("expectedQty = qty(accountNo) + delta", ACCOUNTS)
        self.assertIn("Abs(qty(accountNo) - expectedQty)", ACCOUNTS)
        self.assertLess(ACCOUNTS.index("expectedQty = qty(accountNo) + delta"),
                        ACCOUNTS.index("out.Cells.Clear"))

    def test_failure_marks_old_summary_even_when_quiet(self):
        failure = ACCOUNTS.split("InvalidTransaction:", 1)[1]
        self.assertLess(failure.index("Call MMF口座_まとめ未更新(errText, context)"),
                        failure.index("If Not quiet Then"))
        marker = ACCOUNTS.split("Public Sub MMF口座_まとめ未更新(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('ws.Range("A4").Value = "未更新', marker)
        self.assertIn('ws.Range("K8").Value = reason', marker)
        self.assertNotIn('Clear', marker)
        self.assertNotIn('Range("K2")', marker)
        self.assertNotIn('Range("K5")', marker)
        self.assertIn('.Range("K8").Value = "更新済み"', ACCOUNTS)

    def test_input_and_setting_changes_mark_summary_stale(self):
        event = WB.split("Private Sub Workbook_SheetChange", 1)[1]
        self.assertIn('Case "一般口座", "特定口座"', event)
        self.assertIn('Case "為替データ"', event)
        self.assertIn('Sh.Range("K2,K5")', event)
        self.assertGreaterEqual(event.count("Call MMF口座_まとめ未更新"), 3)

    def test_row_edit_success_does_not_claim_summary_success(self):
        self.assertIn("summaryUpdated = MMF口座_まとめ更新(False)", ROWOPS)
        self.assertIn("If summaryUpdated Then", ROWOPS)
        self.assertIn("ただし口座別まとめは未更新です。", ROWOPS)
        self.assertIn("ws.Activate", ROWOPS)

    def test_detail_has_account_identity_and_handles_error_cells(self):
        self.assertIn('If IsError(src.Cells(rowNo, "K").Value2) Then', PRINT)
        self.assertIn('Replace(accountLabel, Chr$(34), Chr$(34) & Chr$(34))', PRINT)
        self.assertIn('"／" & Replace(accountLabel', PRINT)

    def test_reference_quantity_model_keeps_accounts_independent(self):
        quantities = [100.0, 20.0]
        for account, delta, reported in [(0, -10, 90), (1, 10, 30), (0, 5, 95)]:
            expected = quantities[account] + delta
            self.assertAlmostEqual(expected, reported, places=7)
            quantities[account] = reported
        self.assertEqual(quantities, [95, 30])
        self.assertNotAlmostEqual(quantities[0] - 5, 95, places=7)


if __name__ == "__main__":
    unittest.main()
