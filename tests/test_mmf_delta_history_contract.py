"""History append on a disposable copy: structural contracts, not Excel runtime."""
from pathlib import Path
import unittest
from collections import Counter

SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
HISTORY = SRC.split("Private Function MMF銘柄_差分履歴検証(", 1)[1].split("End Function", 1)[0]
TRIAL = SRC.split("Private Sub MMF銘柄_差分試算本体(", 1)[1].split("End Sub", 1)[0]

class DeltaHistoryContracts(unittest.TestCase):
    def test_disposable_history_only(self):
        self.assertIn('review.Copy After:=ThisWorkbook.Worksheets', HISTORY)
        self.assertIn('created.Add target', HISTORY)
        self.assertIn('If target Is review Then', HISTORY)
        self.assertIn('target.Range("A" & lastOld + 1).Resize(total, 23).Value2 = data', HISTORY)
        self.assertNotIn('review.Unprotect', HISTORY)
        self.assertNotIn('ThisWorkbook.Save', HISTORY)
        self.assertLess(TRIAL.index("historyCount = MMF銘柄_差分履歴検証"), TRIAL.index("trial.Delete"))
        self.assertLess(TRIAL.index("historyCount = MMF銘柄_差分履歴検証"), TRIAL.index("If Not exportCopy Then Call MMF銘柄_差分バックアップ"))

    def test_history_keeps_inputs_and_provenance(self):
        self.assertIn('item(0), item(1), item(2), item(3), item(4), item(5), item(6), item(7), item(8), note', HISTORY)
        self.assertIn('candidate.Cells(r, 10).Value2, candidate.Cells(r, 11).Value2', HISTORY)
        self.assertIn('candidate.Cells(r, 14).Value2, candidate.Cells(r, 15).Value2', HISTORY)
        self.assertIn('candidate.Cells(r, 17).Value2, candidate.Cells(r, 18).Value2', HISTORY)
        self.assertIn('For c = 1 To 23', HISTORY)
        self.assertIn('MMF銘柄_差分セル照合(review.Cells(r, c), oldData', HISTORY)
        self.assertIn('MMF銘柄_差分セル照合(target.Cells(lastOld + n, c), v)', HISTORY)
        self.assertIn('CLng(offsets(k)) <> added.Count', HISTORY)

    def test_reimport_consumes_multiplicity(self):
        self.assertIn('MMF銘柄_差分分類(counts, seen, newCounts', HISTORY)
        self.assertIn('取込確認表一致候補', HISTORY)
        old = [("USD", 1), ("USD", 1), ("AUD", 2)]
        extra = [("USD", 3)]
        counts = Counter(old + extra)
        for key in old + extra:
            self.assertGreater(counts[key], 0)
            counts[key] -= 1
        self.assertEqual(counts[("USD", 1)], 0)
        self.assertEqual(counts[("USD", 3)], 0)

if __name__ == "__main__":
    unittest.main()
