import unittest
from analyze import read,report,Path

class Analysis(unittest.TestCase):
    def setUp(self):
        self.r=read(Path('example.csv'))
    def test_formats(self):
        self.assertEqual(report(self.r),report(read(Path('example.xlsx'))))
    def test_bridge(self):
        for s in ['-220,000.00','-50,000.00','销量影响 200,000.00','房价影响 -120,000.00','23.65','收入增加']:
            self.assertIn(s,report(self.r))
    def test_missing(self):
        self.r[3][2]=''
        self.assertIn('本期预算暂停',report(self.r))
        self.assertIn('对比上年同期',report(self.r))
    def test_mismatch(self):
        self.r[-1][1]='351000'
        self.assertIn('未解释差额为 1,000.00',report(self.r))
    def test_duplicate(self):
        with self.assertRaises(ValueError):
            report(self.r+[self.r[1]])
    def test_rooms(self):
        self.r[1][1]='0'
        self.assertIn('本期实际暂停',report(self.r))
    def test_zero(self):
        self.r[2][1]=self.r[3][1]='0'
        self.assertIn('暂停量价拆解',report(self.r))
