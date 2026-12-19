from pathlib import Path
import unittest
ROOT = Path(__file__).resolve().parents[1]
VBA = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8-sig")
HARNESS = (ROOT / "scripts/Test-MmfPrivateLedger.ps1").read_text(encoding="utf-8-sig")
class NativeScopeContracts(unittest.TestCase):
    def test_scope_selection_precedes_creation_of_review(self):
        block = VBA[VBA.index("Private Sub MMF銘柄_原本取込("):VBA.index("Private Function MMF銘柄_期首読込(")]
        self.assertLess(block.index("Call MMF原本_保護ビューを閉じる(sourceView)"), block.index("Call MMF銘柄_選択画面"))
        self.assertLess(block.index("Call MMF銘柄_選択画面"), block.index("Set review = ThisWorkbook.Worksheets.Add"))
        self.assertIn('ws.Name = "取込対象選択"', VBA)
        self.assertIn("overlap.CountLarge <> picked.CountLarge", VBA)
        self.assertIn("vbYesNo + vbDefaultButton2 + vbExclamation", VBA)
    def test_inclusive_dates_and_opening_not_assumed(self):
        for token in ("d < startDay", "ElseIf d <= endDay Then", "CDbl(totalBefore(code))", "CDbl(accountBefore(acctKey))",
                      "item(4) = Empty: item(5) = Empty: item(6) = Empty: item(7) = Empty",
                      "startDay < sourceStart Or endDay > sourceEnd", "If CLng(counts(code)) = 0 Then item(9) = endDay"):
            self.assertIn(token, VBA)
    def test_selection_persists_scope_and_guards_unsupported_operations(self):
        for token in ('"対象外（選択）"', 'scopeWs.Range("M1:O1")', 'scopeWs.Range("O2").Value2',
                      "Call MMF銘柄_限定取込差分停止", "前年簿価の繰越は1月1日開始"):
            self.assertIn(token, VBA)
        self.assertIn("MMF_NATIVE_SCOPE_SELECTION=PASS", HARNESS)
        for case in ("inclusive", "empty_period", "invalid_range", "unknown_security"):
            self.assertIn('stage = "' + case + '"', VBA)

    def test_declared_source_period_not_inferred_from_prior_balance(self):
        for token in ('coverage = Split(Trim$(CStr(meta(1))), "～")', "declaredStart <> commonStart",
                      "declaredEnd <> lastDay", "tradeDay < declaredStart Or tradeDay > declaredEnd",
                      "coverageStart = commonStart", "allTrades, allOpening, scope, sourceStart",
                      'stage = "bad_coverage"', "coveredFrom <> CDbl(DateSerial(2024, 4, 1))"):
            self.assertIn(token, VBA)

    def test_zero_trade_holdings_require_explicit_currency_and_taxable_account_confirmation(self):
        for token in ("MMF銘柄_無取引選択可能", "MMF銘柄_無取引選択追加",
                      "保有のみ銘柄の口座確認を中止", "保有のみ銘柄の通貨確認を中止",
                      'confirmedCurrency.Add code, ccy', 'item(7) = "取込対象"',
                      'stage = "holding_only"', 'stage = "holding_invalid"'):
            self.assertIn(token, VBA)
        helper = VBA[VBA.index("Private Function MMF銘柄_無取引選択追加"):VBA.index("Private Sub MMF銘柄_選択画面")]
        self.assertIn("Empty, Empty, Empty, Empty, CDbl(item(5)), closingDay, Empty", helper)
        self.assertNotIn("trades.Add", helper)

    def test_nisa_reference_does_not_enter_taxable_openings_or_trades(self):
        for token in ("NISA参考候補", "NISA参考取込", "MMF銘柄_NISA範囲", "MMF銘柄_NISA参考表", 'stage = "nisa_reference"',
                      "stagedNisa.Count = declaredCount", "openingQty = 0#", "NISA口座の混在は未対応",
                      "If allOpening.Count = 0 Then GoTo ScopeOnly", "If Not nisaWs Is Nothing Then nisaWs.Delete"):
            self.assertIn(token, VBA)
        block = VBA[VBA.index("Private Sub MMF銘柄_NISA参考表"):VBA.index("Private Sub MMF銘柄_選択画面")]
        self.assertNotIn("MMF銘柄_作成台帳", block)
        self.assertIn("税務取得費・非課税枠・売却損益の計算ではありません", block)

    def test_corporate_action_core_requires_confirmed_cost_and_nets_same_day(self):
        for token in ("MMF銘柄_分割行候補", "MMF銘柄_分割併合試算", "stagedActions.Count = declaredCount",
                      "If Not confirmed Then GoTo Invalid", "CStr(d) & Chr$(30) & acct",
                      "after = before + delta", "cost / after", "Abs(g + sp - expectedEnd)",
                      'stage = "same_day_net"', 'stage = "bad_account_allocation"'):
            self.assertIn(token, VBA)
        self.assertIn("MMF_CORPORATE_ACTION_CORE=PASS", HARNESS)

    def test_corporate_action_selection_is_separate_and_reported(self):
        for token in ("actionGroups.Add code, actionGroup", "actionSelected.Add code, True",
                      "MMF銘柄_分割選択試算", "MMF銘柄_分割試算表", 'item(7) = "分割併合試算"',
                      "If Not actionWs Is Nothing Then actionWs.Delete", 'stage = "report"',
                      "通常取得費計算に未連携"):
            self.assertIn(token, VBA)
        block = VBA[VBA.index("Private Sub MMF銘柄_分割選択試算"):VBA.index("Private Sub MMF銘柄_選択画面")]
        self.assertIn("vbYesNo + vbDefaultButton2 + vbExclamation", block)
        self.assertIn("申告資料不可", block)
        self.assertNotIn("MMF銘柄_作成台帳", block)

    def test_mixed_equity_action_core_is_bounded_and_uses_existing_disposal(self):
        for token in ("MMF銘柄_売買分割混在試算", "stagedMixed.Count = declaredCount",
                      "MMFDomesticShareDisposal(before, cost, -delta, amount)",
                      "If tradeDays.Exists(key) Then GoTo Invalid",
                      "If CDbl(key) >= td And CDbl(key) <= d Then GoTo Invalid",
                      'stage = "mixed_cost"', 'stage = "mixed_entitlement"',
                      "If g + sp <> expectedEnd Then GoTo Invalid"):
            self.assertIn(token, VBA)
        self.assertIn("MMF_MIXED_CORPORATE_ACTION_CORE=PASS", HARNESS)

    def test_mixed_selection_and_report_are_separate_from_taxable_calculation(self):
        for token in ("mixedGroups.Add code, actionGroup", "mixedSelected.Add code, True",
                      "MMF銘柄_混在選択試算", "MMF銘柄_混在試算表",
                      'item(7) = "売買分割混在試算"', "If Not mixedWs Is Nothing Then mixedWs.Delete",
                      'stage = "mixed_report"', "原本期首取得費", "譲渡損益"):
            self.assertIn(token, VBA)
        block = VBA[VBA.index("Private Sub MMF銘柄_混在選択試算"):VBA.index("Private Sub MMF銘柄_選択画面")]
        self.assertIn("申告資料不可", block)
        self.assertIn("vbYesNo + vbDefaultButton2 + vbExclamation", block)
        self.assertNotIn("MMF銘柄_作成台帳", block)

    def test_mixed_trial_uses_excel_safe_integer_bound(self):
        calc = (ROOT / "source/standard/ModuleMMFCalc.bas").read_text(encoding="utf-8-sig")
        self.assertIn("Private Const MAX_EXCEL_INTEGER As Double = 999999999999999#", calc)
        self.assertIn("Private Const MAX_TRIAL_EXCEL_INTEGER As Double = 999999999999999#", VBA)
        self.assertNotIn("9007199254740991#", VBA)
        self.assertIn("If after > MAX_TRIAL_EXCEL_INTEGER Or cost > MAX_TRIAL_EXCEL_INTEGER", VBA)
        self.assertIn('stage = "mixed_excel_integer_bound"', VBA)

    def test_bond_trial_separates_face_amount_and_confirmed_principal_cash(self):
        for token in ("MMF銘柄_債券行候補", "MMF銘柄_債券全額償還試算", "stagedBonds.Count = declaredCount",
                      "confirmedAmounts.Exists(key)", "delta <> -before", "basis = cost: difference = amount - cost",
                      'stage = "subscription_and_redemption"', 'stage = "foreign_opening"',
                      'stage = "partial_rejected"', 'stage = "missing_amount"'):
            self.assertIn(token, VBA)
        self.assertIn("MMF_BOND_REDEMPTION_CORE=PASS", HARNESS)

    def test_bond_selection_and_report_preserve_confirmed_cash_and_source_evidence(self):
        for token in ("bondGroups.Add code, actionGroup", "bondSelected.Add code, True",
                      "MMF銘柄_債券選択試算", "MMF銘柄_債券試算表",
                      'item(7) = "債券募集償還試算"', "If Not bondWs Is Nothing Then bondWs.Delete",
                      'stage = "bond_report"', "原本全期間の明細と確認済み円貨額"):
            self.assertIn(token, VBA)
        block = VBA[VBA.index("Private Sub MMF銘柄_債券選択試算"):VBA.index("Private Sub MMF銘柄_選択画面")]
        self.assertIn("申告資料不可", block)
        self.assertIn("vbYesNo + vbDefaultButton2 + vbExclamation", block)
        self.assertNotIn("MMF銘柄_作成台帳", block)

    def test_foreign_bond_purchases_are_not_discarded_as_generic_equity_or_subscription_only(self):
        for token in ('Case "募集", "買", "買付"', 'stage = "foreign_bond_native_buy"',
                      'stage = "foreign_bond_purchase"', 'item(5) <> "買"',
                      'v(7) <> 147000#', 'Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc, coveredFrom, , , , br)'):
            self.assertIn(token, VBA)
        helper = VBA[VBA.index("Private Function MMF銘柄_債券行候補"):VBA.index("Private Function MMF銘柄_債券全額償還試算")]
        self.assertIn('InStr(note, "額面100単位当り") = 0', helper)
        self.assertIn('moneyLabel <> "お支払金額"', helper)

    def test_scope_index_navigation_keeps_trial_reports_out_of_taxable_registry(self):
        for token in ("MMF銘柄_全銘柄管理表示", "MMF銘柄_管理行を開く", "MMF銘柄_範囲参照先",
                      "MMF_StartAllSecurities", "MMF_ScopeOpen", 'stage = "scope_navigation"',
                      'Call MMF銘柄_管理画面設定(scopeWs)', 'scopeWs.Range("A4:J"'):
            self.assertIn(token, VBA)
        block = VBA[VBA.index("Public Sub MMF銘柄_管理行を開く"):VBA.index("Private Sub MMF銘柄_管理画面設定")]
        self.assertIn("If targetName = INDEX_NAME Then", block)
        self.assertIn("Call MMF銘柄_リンク処理", block)
        self.assertIn("If hit = 0 Then GoTo Invalid", block)
        self.assertNotIn("MMF銘柄_作成台帳", block)
