import unittest
from openpyxl import Workbook
from tempfile import TemporaryDirectory
from pathlib import Path
from scan import NAMES,read,screen

class Scan(unittest.TestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path=Path(tmp.name)/'sample.xlsx'
        self.w=Workbook()
        self.s=self.w.active
        self.s.append(['科目（万元）']+[f'{m:02}月' for m in range(1,13)])
        for name,val in zip(NAMES,[95,40,15,150,30,10,5,4,2,3,54,10,8,96,78,5,73]):
            self.s.append([name]+[val]*12)

    def run_report(self,unit=None):
        self.w.save(self.path)
        return screen(*read(self.path,unit))

    def test_simple(self):
        r=self.run_report()
        self.assertIn('0 项月度偏离',r)
        self.assertIn('1,800.00',r)
        self.assertIn('经营指标不足',r)

    def test_unit(self):
        self.assertRaises(ValueError,self.run_report,'元')

    def test_other_unit(self):
        self.s['A1']='项目（元）'
        self.assertIn('全年收入 **0.18**',self.run_report())

    def test_duplicate(self):
        self.s['N1']='1月'
        self.assertRaises(ValueError,self.run_report)

    def test_loss(self):
        self.s['B18']=-1
        self.assertIn('1月（-1.00）',self.run_report())

    def test_missing(self):
        self.s['B5']=None
        r=self.run_report()
        self.assertIn('B5 总收入 缺数',r)
        self.assertNotIn('全年收入 **',r)

    def test_two_sides(self):
        self.s['B6']=10
        self.s['C6']=50
        r=self.run_report()
        self.assertIn('人力成本出现反向偏离',r)
        self.assertIn('2 项月度偏离',r)
        self.assertIn('B12 变动成本合计',r)

    def test_kpi(self):
        k=self.w.create_sheet()
        k.append(['指标']+list(range(1,13)))
        k.append(['可售间夜']+[4000]*12)
        k.append(['出租率']+[.6]*11+[.8])
        k.append(['ADR']+[396]*11+[297])
        self.assertIn('12月出租率',self.run_report())

    def test_formula(self):
        self.s['C2']='=1+1'
        self.assertIn('公式无缓存',self.run_report())

    def test_duplicate_account(self):
        self.s.append(['人工成本']+[0]*12)
        self.assertRaises(ValueError,self.run_report)
