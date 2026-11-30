import unittest
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
class SummaryRuntimeContract(unittest.TestCase):
    def test_self_test_wired_before_and_after_save(self):
        ps = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
        self.assertEqual(ps.count("$excel.Run($summaryMacro)"), 2)
        self.assertIn("GENERAL_SUMMARY=PASS", ps)
        self.assertIn("ModuleMMFAccounts.MMFSummarySelfTest", ps)
    def test_synthetic_records_use_production_helpers(self):
        src = (ROOT / "source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8").split("Public Function MMFSummarySelfTest()", 1)[1]
        self.assertEqual(src.count("Call MMF口座_行追加("), 5)
        self.assertIn('Array("年次", "月次", "明細")', src)
        self.assertIn("MMF口座_表示単位集約(rec, CStr(mode))", src)
        self.assertIn('CStr(r(6)) <> ""', src)
        self.assertNotIn("Worksheets", src)
