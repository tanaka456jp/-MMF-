"""Decimal reference for the domestic whole-share example in NTA No. 1466."""

import unittest
from decimal import Decimal, ROUND_CEILING, localcontext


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
