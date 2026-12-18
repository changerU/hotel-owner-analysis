import unittest
from io import BytesIO
from zipfile import ZipFile
from openpyxl import Workbook
from periods import N,M,read,report,parse,audit,compare

def sample(m,y=2023,bad=False):
    w=Workbook()
    s=w.active
    s.append(['项目（万元）',f'{y}年{m}月',f'{y}年1-{m}月累计'])
    for key,x in zip(N,[100,30,10,140,30,10,5,5,3,2,55,10,5,85,70,5,65]):
        s.append([key,x,x*m+int(bad and key=='总收入')])
    f=BytesIO()
    w.save(f)
    return f.getvalue()

def archive(items):
    buf=BytesIO()
    with ZipFile(buf,'w') as z:
        for i,item in enumerate(items):z.writestr(f'sub/{i}.xlsx',item)
    buf.seek(0)
    return buf

class Periods(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.items=[sample(m) for m in M]
        cls.g=read(archive(cls.items))[2023]

    def test_month_order(self):
        self.assertEqual(read(archive(self.items[::-1]))[2023],self.g)

    def test_duplicate(self):
        with self.assertRaisesRegex(ValueError,'重复'):read(archive(self.items[:1]*2))

    def test_missing(self):
        with self.assertRaisesRegex(ValueError,'缺月'):read(archive(self.items[1:]))

    def test_ytd(self):
        g=dict(self.g)
        g[2]=parse(sample(2,bad=True))[1]
        self.assertIn('总收入 C5',report({2023:g}))

    def test_annual(self):
        r=report({2023:self.g,2024:self.g})
        self.assertIn('|总收入|1680.00|1680.00|',r)
        self.assertIn('基数与费用',r)

    def test_gap_year(self):
        self.assertNotIn('年度同比',report({2023:self.g,2025:self.g}))
        self.assertNotIn('季度|',report({2023:self.g,2025:self.g}))

    def test_reversal(self):
        a=audit(2023,self.g)[0]
        b={k:v.copy() for k,v in a.items()}
        b['净利润'][1]+=50
        b['净利润'][11]-=20
        self.assertIn('第4季度减少 20.00',' '.join(compare(2024,a,b,{},{})))

    def test_price(self):
        a=audit(2023,self.g)[0]
        b={k:v.copy() for k,v in a.items()}
        b['客房收入'][2]=90
        self.assertIn('|2月|+10.00|-20.00|-10.00|需复核|',' '.join(compare(2024,a,b,{2:100},{2:110})))
