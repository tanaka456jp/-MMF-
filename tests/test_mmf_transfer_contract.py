"""Static VBA contracts plus independent Decimal reference model; no Excel execution."""
import json
import unittest
from decimal import Decimal as D
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
MOD = (ROOT / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")
SEC = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")

def move(s, g, q, fx, yen):
    m = (q, fx, yen)
    if any(a <= 0 or a > b for a, b in zip(m, s)):
        raise ValueError
    if q == s[0] and m != s:
        raise ValueError
    if q < s[0] and (fx == s[1] or yen == s[2]):
        raise ValueError
    return tuple(a-b for a,b in zip(s,m)), tuple(a+b for a,b in zip(g,m))

class TransferContract(unittest.TestCase):
    def test_updater_and_button(self):
        cfg = json.loads((ROOT / "project.json").read_text(encoding="utf-8"))
        for items in (cfg["components"], cfg["sync"]["managedComponents"]):
            self.assertIn("ModuleMMFTransfer", [i["name"] for i in items])
        self.assertIn('"MMF移管_試算表示"', SEC)

    def test_explicit_scope(self):
        self.assertIn("同一名義・同一金融機関の特定口座から一般口座", MOD)
        self.assertIn("一般→特定、NISA、他社、贈与、分割", MOD)
        self.assertIn("day <= Application.Max(ds, dg)", MOD)
        self.assertIn("根拠資料の記載が必要", MOD)

    def test_preview_only(self):
        self.assertIn("移管試算（未反映・申告資料不可）", MOD)
        self.assertIn("売却代金・譲渡損益は計上しません", MOD)
        self.assertNotIn("spec.Cells(", MOD)
        self.assertNotIn("gen.Cells(", MOD)
        self.assertNotIn("MMF口座_まとめ更新", MOD)

    def test_unsupported_explicit_labels_block_managed_summary_and_print(self):
        for label in ("移管入庫", "移管出庫", "払出し", "株式分割", "一般→特定"):
            self.assertIn('"' + label + '"', MOD)
        self.assertIn("Select Case kind", MOD)
        accounts = (ROOT / "source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8")
        printing = (ROOT / "source/standard/ModuleMMFPrint.bas").read_text(encoding="utf-8")
        events = (ROOT / "source/document/ThisWorkbook.cls").read_text(encoding="utf-8")
        self.assertIn("rowNo = MMF移管_未対応行(sourceWs)", accounts)
        self.assertIn("rowNo = MMF移管_未対応行(src)", printing)
        self.assertIn("MMF移管_未対応行(ActiveSheet)", events)
        self.assertIn("If MMF銘柄_口座種別(ws) = \"\" Then Exit Function", MOD)

    def test_validated_latest_balance(self):
        self.assertIn('ws.Cells(r, "K").HasFormula', MOD)
        self.assertIn('ws.Cells(r, "K").Value2) <> "OK"', MOD)
        self.assertIn("expected = qty + buy - sell", MOD)
        self.assertIn("If Abs(qty - expected)", MOD)

    def test_partial_and_full_conservation(self):
        s = (D(1000),D(10),D(1500))
        g = (D(500),D(5),D(650))
        for m in ((D(400),D(4),D(600)),s):
            sa,ga=move(s,g,*m)
            self.assertEqual(tuple(a+b for a,b in zip(sa,ga)), tuple(a+b for a,b in zip(s,g)))
        self.assertEqual(move(s,g,*s)[0], (0,0,0))
        self.assertIn("afterS = Array(sq - movedQty, sf - movedFX, sy - movedJPY)", MOD)
        self.assertIn("afterG = Array(gq + movedQty, gf + movedFX, gy + movedJPY)", MOD)

    def test_invalid_transfer_amounts(self):
        s=(D(1000),D(10),D(1500)); g=(D(0),D(0),D(0))
        for m in ((1001,5,500),(1000,5,1500),(500,10,100),(0,1,1),(500,1,0)):
            with self.assertRaises(ValueError):
                move(s,g,*map(D,m))
        self.assertIn("If movedQty = sq Then", MOD)
        self.assertIn("If movedFX <> sf Or movedJPY <> sy Then GoTo Invalid", MOD)

if __name__ == "__main__":
    unittest.main()
