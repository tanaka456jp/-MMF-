from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
VBA = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8-sig")
HARNESS = (ROOT / "scripts/Test-MmfPrivateLedger.ps1").read_text(encoding="utf-8-sig")

class AllSecurityNativeContracts(unittest.TestCase):
    def test_all_security_schema_is_distinct_and_uses_settlement(self):
        for token in ("MMF銘柄_全銘柄残高形式", "MMF銘柄_全銘柄原本解析", 'source.Worksheets("残高明細")',
                      "qty = CDbl(a(r, 8))", "actualDelta - CDbl(b(j, 5))",
                      "matched <> sourceCount", "MMF銘柄_全銘柄行鍵", "If Not counts.Exists(key) Then GoTo Invalid"):
            self.assertIn(token, VBA)

    def test_partial_import_requires_explicit_consent_and_keeps_scope(self):
        for token in ("NISA等：口座別計算の対応が必要", "未対応取引：", "無取引：取引通貨の明示確認が必要",
                      "vbYesNo + vbDefaultButton2 + vbExclamation", "自動試験では部分取込を承認しません",
                      'scopeWs.Name = "原本取込範囲"', "If Not scopeWs Is Nothing Then scopeWs.Delete",
                      "全銘柄形式の追加取込は未対応"):
            self.assertIn(token, VBA)

    def test_real_excel_fixture_and_negative_cases(self):
        self.assertIn("MMF銘柄_全銘柄形式自己試験", HARNESS)
        self.assertIn("MMF_ALL_SECURITY_NATIVE_SCHEMA=PASS", HARNESS)
        self.assertIn('stage = "bad_formula"', VBA)
        self.assertIn('stage = "bad_union"', VBA)
        self.assertIn('item(7) <> "未取込"', VBA)

    def test_shared_headers_of_reference_views_are_excluded_not_double_counted(self):
        self.assertIn('Case "取引一覧（統合）", "分配金・配当・利金（参考）", "資金移動・その他（参考）"', VBA)
        self.assertIn('raw.Name = "分配金・配当・利金（参考）"', VBA)
        self.assertIn('raw.Name = "資金移動・その他（参考）"', VBA)
        self.assertIn("If sheets.Exists(raw.Name) Then GoTo Invalid", VBA)
