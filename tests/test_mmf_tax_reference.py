"""Decimal reference for the domestic whole-share example in NTA No. 1466."""

import unittest
from datetime import date
from decimal import Decimal, ROUND_CEILING, localcontext
from pathlib import Path


class MMFTaxReference(unittest.TestCase):
    def test_two_disposals_require_rounded_carry_cost(self):
        with localcontext() as context:
            context.prec = 40
            first_quantity = Decimal(5000 + 2000)
            first_cost = Decimal(4_000_000 + 1_700_000)
            first_sold = Decimal(3000)
            first_unit = (first_cost / first_quantity).to_integral_value(rounding=ROUND_CEILING)
            first_basis = first_unit * first_sold
            self.assertEqual(first_basis, 2_445_000)
            self.assertEqual(Decimal(2_700_000) - first_basis, 255_000)

            carried_quantity = first_quantity - first_sold
            carried_cost = first_unit * carried_quantity
            self.assertEqual(carried_cost, 3_260_000)
            second_quantity = carried_quantity + 5000
            second_cost = carried_cost + 4_350_000
            second_unit = (second_cost / second_quantity).to_integral_value(rounding=ROUND_CEILING)
            second_basis = second_unit * 6000
            self.assertEqual(second_basis, 5_076_000)
            self.assertEqual(Decimal(5_700_000) - second_basis, 624_000)
            last_quantity = second_quantity - 6000
            last_basis = second_unit * last_quantity
            self.assertEqual(last_basis, 2_538_000)
            self.assertEqual(Decimal(2_000_000) - last_basis, -538_000)

            # Proportional movement is useful for the unrounded ledger projection.
            # It produces different figures even when the input events match exactly.
            proportional_first = first_cost * first_sold / first_quantity
            proportional_second = (first_cost - proportional_first + 4_350_000) * 6000 / second_quantity
            self.assertEqual((first_basis - proportional_first).quantize(Decimal("0.01")), Decimal("2142.86"))
            self.assertEqual((second_basis - proportional_second).quantize(Decimal("0.01")), Decimal("4571.43"))


    def test_stock_tax_report_reconciles_source_before_replaying_sales(self):
        root = Path(__file__).resolve().parents[1]
        securities = (root / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8-sig")
        transfers = (root / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8-sig")
        report = securities.split("Public Sub MMF銘柄_商品別取得費()", 1)[1].split("End Sub", 1)[0]
        self.assertLess(report.index("MMF移管_商品別取得費履歴"), report.index("MMF商品別取得費明細"))
        self.assertLess(report.index("MMF商品別取得費明細"), report.index("Workbooks.Add"))
        reader = transfers.split("Public Function MMF移管_商品別取得費履歴(", 1)[1].split("End Function", 1)[0]
        self.assertIn("MMF移管_保存済統合候補(True)", reader)
        self.assertLess(reader.index("MMF移管_取引円貨額照合"), reader.index("Set MMF移管_商品別取得費履歴 = replay"))
        check = transfers.split("Private Sub MMF移管_取引円貨額照合(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("MMF為替_取得(raw(1, 1), raw(1, 8), ccy)", check)
        self.assertIn("If yen <> CDbl(rec(11)) Then GoTo Invalid", check)


    def test_fund_and_mmf_denominations_apply_separate_rounding(self):
        with localcontext() as context:
            context.prec = 40
            domestic_unit = (Decimal(10000) * 10000 / 10003).to_integral_value(rounding=ROUND_CEILING)
            self.assertEqual(domestic_unit, 9998)
            domestic_cost = domestic_unit * 3 / 10000
            self.assertEqual(domestic_cost, Decimal("2.9994"))
            self.assertEqual(4 - domestic_cost, Decimal("1.0006"))
            mmf_unit = (Decimal(15000) / 9999).quantize(Decimal("0.0001"), rounding=ROUND_CEILING)
            self.assertEqual(mmf_unit, Decimal("1.5002"))
            self.assertEqual(mmf_unit * 5000, 7501)
            self.assertEqual(mmf_unit * 4999, Decimal("7499.4998"))
            self.assertEqual(7600 - mmf_unit * 5000, 99)


    def test_receipt_date_year_and_confirmed_source_are_independent(self):
        executed = date(2024, 12, 30)
        received = date(2025, 1, 6)
        gain = Decimal(6000) - Decimal(10000) * Decimal(5) / 10
        self.assertEqual({executed.year: gain}, {2024: Decimal(1000)})
        self.assertEqual({received.year: gain}, {2025: Decimal(1000)})
        root = Path(__file__).resolve().parents[1]
        ledgers = (root / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8-sig")
        report = (root / "source/standard/ModuleMMFCalc.bas").read_text(encoding="utf-8-sig")
        self.assertIn('dates.Add CStr(rowNo), receipt', ledgers)
        self.assertIn('review.Cells(r, "V").HasFormula Or Not review.Cells(r, "V").Locked', ledgers)
        self.assertIn('If IsEmpty(receipt) Then GoTo MissingReceipt', report)
        self.assertIn('CDbl(receipt) < priorReceipt', report)


    def test_nomura_listed_stock_buys_precede_same_day_sales(self):
        opening_shares, opening_cost = Decimal(100), Decimal(1000)
        same_day_shares, same_day_cost = Decimal(100), Decimal(3000)
        sold, proceeds = Decimal(50), Decimal(1200)
        unit = (opening_cost + same_day_cost) / (opening_shares + same_day_shares)
        self.assertEqual(unit * sold, Decimal(1000))
        self.assertEqual(proceeds - unit * sold, Decimal(200))
        self.assertEqual(unit * (opening_shares + same_day_shares - sold), Decimal(3000))

    def test_nomura_fund_settlement_priority_and_configured_rounding(self):
        opening_quantity, opening_cost = Decimal(300), Decimal(400)
        later_buy_quantity, later_buy_cost = Decimal(200), Decimal(331)
        sold, proceeds = Decimal(100), Decimal(150)
        display_quantity = Decimal(100)
        rounding_unit = Decimal("0.01")
        unit = (opening_cost * display_quantity / opening_quantity).quantize(rounding_unit, rounding=ROUND_CEILING)
        basis = unit * sold / display_quantity
        remaining = unit * (opening_quantity - sold) / display_quantity
        self.assertEqual(unit, Decimal("133.34"))
        self.assertEqual(basis, Decimal("133.34"))
        self.assertEqual(proceeds - basis, Decimal("16.66"))
        self.assertEqual(remaining, Decimal("266.68"))
        self.assertEqual(remaining + later_buy_cost, Decimal("597.68"))
        last_qty = opening_quantity - sold + later_buy_quantity
        self.assertEqual(last_qty, Decimal(400))
        full_basis = unit * opening_quantity / display_quantity
        self.assertEqual(full_basis, Decimal("400.02"))
        self.assertEqual(Decimal(450) - full_basis, Decimal("49.98"))
        self.assertEqual(unit * (opening_quantity - opening_quantity) / display_quantity + later_buy_cost, Decimal(331))
        buy_first_unit = ((opening_cost + later_buy_cost) * display_quantity / (opening_quantity + later_buy_quantity))
        self.assertEqual(buy_first_unit.quantize(rounding_unit, rounding=ROUND_CEILING), Decimal("146.20"))
