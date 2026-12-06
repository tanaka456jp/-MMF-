"""General-account unit acquisition cost: independent model and VBA wiring contracts."""
import re
import unittest
from decimal import Decimal as D
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = (ROOT / "source/standard/ModuleMMFAccounts.bas").read_text(encoding="utf-8")

def unit(qty, cost):
    return cost / qty if qty > 0 else None

class GeneralUnitPrice(unittest.TestCase):
    def test_all_record_types_pass_general_cost_separately(self):
        calls = re.findall(r"MMF口座_行追加 records,.*?(?:True|False)(?:, qty\(2\), qty\(1\))?", SRC, re.S)
        self.assertEqual(len(calls), 6)
        no_trade = [call for call in calls if "無取引・原本基準日現在" in call]
        self.assertEqual(len(no_trade), 1)
        self.assertIn("qty(2), qty(1), cost(1) + cost(2), cost(1), valuePerUnit, True", no_trade[0])
        for call in calls:
            self.assertIn("cost(1) + cost(2), cost(1), valuePerUnit,", call)
        self.assertIn("Set sourceWs = gen", SRC)
        self.assertIn("genQty = generalBalance", SRC)
        self.assertIn("genQty = general", SRC)
        self.assertIn('avgPrice = ""', SRC)
        self.assertIn("If genQty > 0# Then avgPrice = generalCost / genQty", SRC)
        self.assertNotIn("totalCost / total", SRC)

    def test_general_only_not_combined(self):
        gq, gc, sq, sc = map(D, (100, 150, 200, 400))
        self.assertEqual(unit(gq, gc), D("1.5"))
        self.assertNotEqual(unit(gq, gc), (gc + sc)/(gq + sq))
        sq += 100
        sc += 500
        self.assertEqual(unit(gq, gc), D("1.5"))
        self.assertEqual(unit(gq + 100, gc + 250), D("2"))
        self.assertIsNone(unit(D(0), D(0)))

    def test_display_modes_keep_last_general_unit(self):
        self.assertIn("avg = r(6)", SRC)
        self.assertIn("groupSpec, groupGen, avg, endQty, endForeign", SRC)
        self.assertIn("result.Add r", SRC)
        self.assertIn('"一般口座" & vbLf & "取得単価（円）"', SRC)
        self.assertIn('NumberFormat = "0.#########"', SRC)
        self.assertIn("一般口座のみの円貨簿価÷残高数量", SRC)

    def test_total_columns_unchanged_and_zero_quantity_validation(self):
        self.assertIn("total = specificBalance + generalBalance", SRC)
        self.assertIn("lastAmount = totalCost", SRC)
        self.assertIn("WorksheetFunction.Round(total * valuePerUnit, 0)", SRC)
        self.assertIn("qty(accountNo) = 0# And cost(accountNo) <> 0#", SRC)

if __name__ == "__main__":
    unittest.main()
