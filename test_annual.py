import unittest
from annual import D,load,report,fee,budget,score,unique

class Annual(unittest.TestCase):
    def setUp(self):
        self.d=load('demo/annual.json')
        self.c=self.d['合同']
        self.b=self.d['预算']
        self.s=self.d['总经理']

    def test_bridge(self):
        self.assertEqual(fee(self.d)[1:4],(19000000,380000,5020000))
        self.assertEqual(fee(self.d)[-1],2000)

    def test_three_gaps(self):
        for s in ['申报减复算 38,000','复算减累计预提 -8,000','复算减实付 32,000']:
            self.assertIn(s,report(self.d))

    def test_approved(self):
        self.b['批准']=False
        self.assertIn('暂停本项',report(self.d))
        self.assertIn('96.80',report(self.d))

    def test_driver(self):
        self.b['出租率']=0.74
        self.assertEqual(budget(self.d)[2],180000)
        self.assertRaises(ValueError,fee,self.d)

    def test_gap(self):
        self.b['费用']+=1
        self.assertRaises(ValueError,fee,self.d)

    def test_cap(self):
        self.d['实际']['GOP']=7000000
        self.assertEqual(fee(self.d)[-1],47500)

    def test_no_double_charge(self):
        self.c['另扣基本费']=False
        self.assertEqual(fee(self.d)[-1],40000)

    def test_zero(self):
        self.d['实际']['GOP']=0
        self.assertEqual(fee(self.d)[-1],0)

    def test_band(self):
        self.c.update(模式='全额单档',档位=[{'起点':0,'费率':0},{'起点':0.3,'费率':0.03}],封顶率=None)
        self.d['实际']['GOP']=6080000
        self.assertEqual(fee(self.d)[-1],171000)
        self.d['实际']['GOP']-=1
        self.assertEqual(fee(self.d)[-1],0)

    def test_missing(self):
        self.c['已付']=None
        self.assertIn('复算减实付 待补凭证',report(self.d))

    def test_mode(self):
        self.c['模式']='累进'
        self.assertRaises(ValueError,fee,self.d)

    def test_score(self):
        self.assertIn('模拟奖金 96,800.00 元。',score(self.s))
        self.assertIn('合计 90.00 分。',score(self.d['业主内部']))

    def test_veto(self):
        self.s['否决']=True
        self.assertIn('模拟奖金 0.00 元。',score(self.s))

    def test_weights(self):
        self.s['指标'][0]['权重']=0.4
        self.assertRaises(ValueError,score,self.s)

    def test_plan(self):
        self.s['批准']=False
        self.assertRaises(ValueError,score,self.s)

    def test_contract(self):
        self.c['已核对']=False
        self.assertRaises(ValueError,fee,self.d)

    def test_json(self):
        self.assertRaises(ValueError,unique,[('收入',1),('收入',2)])
