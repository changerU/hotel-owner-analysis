import subprocess,sys,unittest
from pathlib import Path

class Integration(unittest.TestCase):
    def run_file(self,script,target):
        return subprocess.check_output([sys.executable,'-X','utf8',script,target],text=True,encoding='utf8').strip()

    def test_month(self):
        for path in ['example.xlsx','example.csv']:
            self.assertEqual(self.run_file('analyze.py',path),Path('example.md').read_text(encoding='utf8').strip())

    def test_year(self):
        self.assertEqual(self.run_file('annual.py','demo/annual.json'),Path('demo/annual.md').read_text(encoding='utf8').strip())

    def test_no_default(self):
        r=subprocess.run([sys.executable,'-X','utf8','annual.py','templates/annual.json'],capture_output=True)
        self.assertNotEqual(r.returncode,0)
        self.assertFalse(r.stdout)
