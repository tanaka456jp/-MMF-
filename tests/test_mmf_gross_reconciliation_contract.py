"""Independent synthetic reconciliation model plus source contracts; no private ledger data."""
import unittest
from decimal import Decimal as D
from pathlib import Path

SRC = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
RECON = SRC.split("Private Function MMF銘柄_原本期首(", 1)[1].split("End Function", 1)[0]

def reconcile(trades, snapshots):
    balance = None
    cursor = 0
    prior_day = 0
    for day, ending, prior, buy, sell, delta in snapshots:
        if day <= prior_day or None in (ending, buy, sell, delta):
            raise ValueError("invalid snapshot")
        if balance is None:
            balance = ending - delta
        elif prior is None or prior != balance:
            raise ValueError("previous balance mismatch")
        gross_buy = gross_sell = D(0)
        while cursor < len(trades) and trades[cursor][0] <= day:
            _, b, s = trades[cursor]
            gross_buy += b
            gross_sell += s
            cursor += 1
        if (gross_buy, gross_sell, gross_buy - gross_sell) != (buy, sell, delta):
            raise ValueError("gross mismatch")
        balance += delta
        if balance != ending:
            raise ValueError("ending mismatch")
        prior_day = day
    if balance is None or cursor != len(trades):
        raise ValueError("uncovered trades")
    return balance

class GrossReconciliation(unittest.TestCase):
    def test_valid_two_periods(self):
        self.assertEqual(reconcile([(1, 30, 0), (2, 0, 10), (3, 5, 0)],
                                   [(2, 120, None, 30, 10, 20), (3, 125, 120, 5, 0, 5)]), 125)

    def test_offsetting_missing_buy_and_sell_not_hidden(self):
        with self.assertRaisesRegex(ValueError, "gross mismatch"):
            reconcile([], [(2, 100, None, 30, 30, 0)])

    def test_previous_balance_mismatch(self):
        with self.assertRaisesRegex(ValueError, "previous balance"):
            reconcile([(1, 10, 0)], [(1, 110, None, 10, 0, 10), (2, 110, 109, 0, 0, 0)])

    def test_source_wiring(self):
        for fragment in ("grossBuy = grossBuy +", "grossSell = grossSell +",
                         "delta = grossBuy - grossSell",
                         "Abs(grossBuy - MMF銘柄_数値(balance.Cells(r, 6).Value2))",
                         "Abs(grossSell - MMF銘柄_数値(balance.Cells(r, 7).Value2))",
                         "sourceDelta = CDbl(balance.Cells(r, 8).Value2)",
                         "Abs(delta - sourceDelta)",
                         "Abs(expected - MMF銘柄_数値(balance.Cells(r, 5).Value2))"):
            self.assertIn(fragment, RECON)

if __name__ == "__main__":
    unittest.main()
