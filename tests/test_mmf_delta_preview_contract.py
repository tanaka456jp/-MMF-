"""Difference preview: independent multiset model and VBA source contracts."""
from collections import Counter
from pathlib import Path
import unittest

SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
PREVIEW = SRC.split("Public Sub MMF銘柄_差分候補()", 1)[1].split("End Sub", 1)[0]
CLASSIFY = SRC.split("Private Function MMF銘柄_差分分類(", 1)[1].split("End Function", 1)[0]

def classify(old, new):
    old_counts = Counter(key for key, day in old)
    new_counts = Counter(key for key, day in new)
    seen = Counter()
    cutoff = max(day for key, day in old)
    results = []
    for key, day in new:
        seen[key] += 1
        if seen[key] <= old_counts[key]:
            results.append("match")
        elif day <= cutoff:
            results.append("historical-review")
        elif new_counts[key] > 1:
            results.append("multiple-review")
        else:
            results.append("new-candidate")
    return results, sum((old_counts - seen).values())

class DeltaPreviewContracts(unittest.TestCase):
    def test_reimport_does_not_create_new_candidates(self):
        old = [("a", 1), ("a", 1), ("b", 2)]
        self.assertEqual(classify(old, old), (["match"] * 3, 0))

    def test_multiplicity_is_not_set_deduplication(self):
        self.assertEqual(classify([("a", 1)], [("a", 1), ("a", 1), ("b", 2), ("b", 2)]),
                         (["match", "historical-review", "multiple-review", "multiple-review"], 0))

    def test_overlap_and_missing_prior_rows_are_reported(self):
        self.assertEqual(classify([("a", 1), ("b", 2)], [("c", 2), ("d", 3)]),
                         (["historical-review", "new-candidate"], 2))

    def test_source_wiring_and_read_only_boundary(self):
        self.assertIn("CLng(seen(key)) <= CLng(oldCounts(key))", CLASSIFY)
        self.assertIn("dayNo <= cutoff", CLASSIFY)
        self.assertIn("CLng(newCounts(key)) > 1", CLASSIFY)
        self.assertIn("Application.AutomationSecurity = 3", PREVIEW)
        self.assertIn("Set sourceView = MMF原本_保護ビューで開く(CStr(file))", PREVIEW)
        self.assertIn("MMF原本_保護ビューを閉じる(sourceView)", PREVIEW)
        self.assertIn("MMF銘柄_原本期首(balance, raw.Name, ccy, a)", PREVIEW)
        self.assertIn("既存明細を削除しません", PREVIEW)
        self.assertIn("現行台帳との一致・口座・円貨額・取得費は未確認", PREVIEW)
        self.assertIn("既存の差分候補を自動上書きしません", PREVIEW)
        self.assertNotIn("ThisWorkbook.Save", PREVIEW)
        self.assertNotIn('review.Range("A5', PREVIEW)
        self.assertNotIn('ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1).Value', PREVIEW)

if __name__ == "__main__":
    unittest.main()
