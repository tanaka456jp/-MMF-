"""Multi-security import/navigation source contracts, not Excel runtime tests."""
import unittest
import json
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
MODULE = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
ACCOUNTS = (ROOT / "source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8")
WB = (ROOT / "source/document/ThisWorkbook.cls").read_text(encoding="utf-8")
PRINT = (ROOT / "source/standard/ModuleMMFPrint.bas").read_text(encoding="utf-8")
ROW = (ROOT / "source/standard/ModuleMMFRowOps.bas").read_text(encoding="utf-8")

class SecuritiesContracts(unittest.TestCase):
    def test_updater_and_open(self):
        config = json.loads((ROOT / "project.json").read_text(encoding="utf-8"))
        for group in (config["components"], config["sync"]["managedComponents"]):
            self.assertIn("ModuleMMFSecurities", [c["name"] for c in group])
        self.assertIn("Call MMF銘柄_起動時設定", WB)
        self.assertIn("Call MMF銘柄_操作メニュー表示", WB)

    def test_read_only_and_no_overwrite(self):
        self.assertIn("Set sourceView = MMF原本_保護ビューで開く(CStr(file))", MODULE)
        self.assertIn("Application.AutomationSecurity = 3", MODULE)
        self.assertIn("MMF原本_保護ビューを閉じる(sourceView)", MODULE)
        self.assertIn("既存計算を上書きしません", MODULE)
        self.assertIn("For Each ws In created", MODULE)
        self.assertIn("If writtenLast >= FIRST_INDEX Then", MODULE)
        self.assertIn('ix.Range("A5:F" & writtenLast).ClearContents', MODULE)

    def test_explicit_schema_and_special_transactions_blocked(self):
        for field in ("銘柄コード", "銘柄名", "口座区分", "期首ゼロ確認", "金額確認"):
            self.assertIn(field, MODULE)
        self.assertIn("移管・分割等を通常売買として扱いません", MODULE)
        self.assertIn('If acct <> "一般口座" And acct <> "特定口座"', MODULE)
        self.assertIn("yenAmount <> fxAmount", MODULE)
        self.assertIn("rate = 1#", MODULE)
        self.assertIn("Select Case fxType", MODULE)
        self.assertIn("If rate <> 0 And rate <> 1#", MODULE)

    def test_preflight_before_ledger_creation(self):
        self.assertLess(MODULE.index("For r = 1 To UBound(a, 1)"),
                        MODULE.index("Call MMF銘柄_作成台帳(template,"))
        self.assertIn('key = code & Chr$(30) & acct', MODULE)
        self.assertIn("If dt < CDbl(lastDates(key))", MODULE)

    def test_three_sheets_and_catalog_link(self):
        for suffix in ("一般口座", "特定口座", "口座別まとめ"):
            self.assertIn('prefix & "' + suffix + '"', MODULE)
        self.assertIn("Workbook_SheetFollowHyperlink", WB)
        self.assertIn("ws.Visible = xlSheetHidden", MODULE)
        self.assertIn("ws.Visible = xlSheetVisible", MODULE)
        self.assertIn("MMF銘柄_登録行", MODULE)
        self.assertIn("printView.Visible = xlSheetHidden", MODULE)
        self.assertIn("out.Visible = xlSheetVisible", PRINT)

    def test_reuses_summary_calculation_and_print(self):
        self.assertIn("MMF口座_まとめ更新(False, gen)", MODULE)
        self.assertIn("MMF銘柄_関連名(GENERAL_LEDGER, context)", ACCOUNTS)
        self.assertIn("MMF銘柄_関連名(SPECIFIC_LEDGER, context)", ACCOUNTS)
        self.assertIn('If managed Then .Range("H5").Value = "合計取得費（円）"', ACCOUNTS)
        self.assertIn("lastAmount = totalCost", ACCOUNTS)
        self.assertIn("MMF銘柄_口座種別(returnWs)", PRINT)
        self.assertIn("MMF銘柄_口座種別(ws)", ROW)

if __name__ == "__main__":
    unittest.main()
