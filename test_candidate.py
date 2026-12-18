from unittest import TestCase
from pathlib import Path
from decimal import Decimal as D
from tempfile import TemporaryDirectory
from openpyxl import Workbook
import mapped,policy,annual,reconcile
from periods import N

class Candidate(TestCase):
    def setUp(self):
        self.c=annual.load('profiles/month.json')
        self.rows=mapped.flat(Path('demo/alternate.csv'))
        self.p=annual.load('profiles/property.json')

    def test_alternate(self):
        self.assertEqual(mapped.report(Path('demo/alternate.csv'),self.c).strip(),Path('demo/alternate.md').read_text(encoding='utf8').strip())

    def test_merge(self):
        table,_=mapped.convert(self.rows,self.c)
        self.assertEqual(table[-2][1:],[130000,70000,70000])

    def test_missing_part(self):
        self.rows[-2][-1]=''
        self.assertIsNone(mapped.convert(self.rows,self.c)[0][-2][1])

    def test_unknown(self):
        with self.assertRaises(ValueError):mapped.convert(self.rows+[['Mystery',1,1,1]],self.c)

    def test_duplicate(self):
        with self.assertRaises(ValueError):mapped.convert(self.rows+[self.rows[2]],self.c)

    def test_xlsx(self):
        with TemporaryDirectory() as tmp:
            f=Path(tmp)/'sample.xlsx'
            w=Workbook()
            for r in self.rows:w.active.append(r)
            w.save(f)
            self.assertIn('530,000.00',mapped.report(f,self.c))

    def test_unit(self):
        self.c['单位']='美元'
        with self.assertRaises(ValueError):mapped.convert(self.rows,self.c)

    def test_month_rates(self):
        p=self.p['预算']
        p['租金']=[8]*11+[13]
        t=policy.targets(policy.validate(p),12,dict.fromkeys(N[:3],D(100)),[D(100)]*17)
        self.assertEqual(t[0],105)
        self.assertEqual(t[4],26)
        self.assertEqual(t[11],13)

    def test_bad_rate(self):
        self.p['预算']['人力成本']=26
        with self.assertRaises(ValueError):policy.validate(self.p['预算'])

    def test_bad_months(self):
        self.p['预算']['租金']=[1]
        with self.assertRaises(ValueError):policy.validate(self.p['预算'])

    def test_bad_split(self):
        with self.assertRaisesRegex(ValueError,'合计'):policy.allocation([('人力成本','固定比例',.5,.5,.5)])

    def test_other_fee(self):
        d=annual.load('demo/annual.json')
        d['合同'].update(基本费率=D('.015'),奖励率=D('.08'))
        self.assertEqual(annual.fee(d)[2],285000)
        self.assertEqual(annual.fee(d)[-1],9200)

    def test_fee_conflict(self):
        from unittest.mock import patch
        with patch('reconcile.contract',return_value=(D('.01'),D('.08'))):
            with self.assertRaisesRegex(ValueError,'费率与合同不符'):
                reconcile.checked_rates([],2024,'演示乙店',self.p)
