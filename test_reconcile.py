import unittest
from reconcile import direction,contract,put,money,D,pct

class Cross(unittest.TestCase):
    def test_negative(self):
        self.assertEqual(direction(-2,-5),'增亏')
        self.assertEqual(direction(-5,-2),'减亏')
    def test_turn(self):
        self.assertEqual(direction(-1,4),'扭亏为盈')
        self.assertEqual(direction(2,-4),'由盈转亏')
    def test_zero(self):
        self.assertIn('零基数',direction(0,5))
    def test_duplicate(self):
        self.assertRaises(ValueError,put,{'a':1},'a',3)
    def test_no_contract(self):
        self.assertRaises(ValueError,contract,[],2024,'甲店')
    def test_money(self):
        self.assertEqual(money(D('3.125')),D('3.13'))
    def test_pct(self):
        self.assertEqual(pct('2.5%'),D('0.025'))
    def test_clause(self):
        doc='甲店 自2024年1月1日 按季度结算 各部门总收入占酒店总收入 预算GOP以双方确认 不含租金、折旧摊销及税费 按酒店总收入的1%按月计提基础管理费 按自然年度实际GOP超出预算GOP部分的5%计提奖励管理费'
        self.assertEqual(contract([doc],2024,'甲店'),(D('.01'),D('.05')))
        self.assertRaises(ValueError,contract,[doc+'封顶'],2024,'甲店')
