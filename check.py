"""Synthetic annual EX-10.22 formula only. All amounts share one unit."""
from decimal import Decimal as D
import unittest

def example_fee(gop, approved_budget, eligible_revenue):
    if None in (gop, approved_budget, eligible_revenue):
        raise ValueError("缺少合同口径年度数据或有效预算")
    actual, target, revenue = [D(str(x)) for x in (gop, approved_budget, eligible_revenue)]
    if not all(x.is_finite() for x in (actual, target, revenue)) or revenue < 0:
        raise ValueError("请检查输入")
    return min(max(D(0), actual-target)*D("0.10"), revenue*D("0.0025"))

class FeeTest(unittest.TestCase):
    def test_cap(self):
        self.assertEqual(example_fee(1400,1000,8000),20)
    def test_below_cap(self):
        self.assertEqual(example_fee(1100,1000,8000),10)
    def test_target(self):
        self.assertEqual(example_fee(1000,1000,8000),0)
    def test_shortfall(self):
        self.assertEqual(example_fee(900,1000,8000),0)
    def test_missing(self):
        for row in [(None,1000,8000),(1400,None,8000),(1400,1000,None)]:
            with self.assertRaises(ValueError):
                example_fee(*row)

if __name__ == "__main__":
    unittest.main()
