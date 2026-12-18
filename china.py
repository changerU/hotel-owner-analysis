"""Historical Guangzhou illustration only. Inputs in yuan."""
from decimal import Decimal as D, ROUND_HALF_UP
import unittest

def reward(gop, revenue):
    if gop is None or revenue is None:
        raise ValueError("缺少合同口径数据")
    g, r = map(lambda x: D(str(x)), (gop, revenue))
    if not g.is_finite() or not r.is_finite() or r <= 0:
        raise ValueError("请核对合同口径")
    pct = 4 if g*100 >= r*35 else 3 if g*100 >= r*30 else 2 if g*100 >= r*20 else 0
    return (g*pct/100).quantize(D("0.01"), rounding=ROUND_HALF_UP).copy_abs()

class TestChina(unittest.TestCase):
    def test_bands(self):
        for profit, expected in [(-1,0),(19,0),(20,"0.40"),(30,"0.90"),(35,"1.40")]:
            with self.subTest(profit=profit):
                self.assertEqual(reward(profit,100),D(expected))
    def test_edge(self):
        self.assertEqual(reward(2999999,10000000),D("59999.98"))
        self.assertEqual(reward(3000000,10000000),90000)
    def test_invalid(self):
        for args in [(None,1),(1,None),(1,0),(1,-1)]:
            with self.assertRaises(ValueError):
                reward(*args)

if __name__ == "__main__":
    unittest.main()
