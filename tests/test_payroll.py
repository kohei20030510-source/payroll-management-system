import unittest,sys,tempfile,csv
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from payroll import calculate,export_excel,day,clock,yen,read_csv
from openpyxl import load_workbook
S=Path(__file__).resolve().parents[1]/'sample'
class PayrollTest(unittest.TestCase):
    def result(self,**overrides):
        args=dict(seats=S/'seats.csv',punches=S/'punches.csv',rates=S/'rates.csv',month='2026-12',campus='DEMO',cutoff='2026-12-09',allowance=100,contracts=S/'contracts.csv',manual=S/'manual.csv');args.update(overrides);return calculate(**args)
    def test_totals(self):
        r=self.result();a,b=r['monthly'];self.assertEqual((a['1:1分'],a['1:2分'],a['代理分'],a['研修分']),(120,60,30,15));self.assertEqual(a['支給額（暫定）'],6200);self.assertEqual(b['支給額（暫定）'],3000)
    def test_exclusion_and_duplicates(self):
        r=self.result();self.assertEqual(r['counts'],{'対象外・未来日':2,'振替対象欠席':1,'重複行':1,'未配当行':0});self.assertEqual(len(r['detail']),5)
    def test_warning(self):
        r=self.result();self.assertTrue(any('退室未記録' in x['確認事項'] for x in r['warnings']));self.assertTrue(any('チューター候補' in x['確認事項'] for x in r['warnings']))
    def test_cutoff(self):
        self.assertEqual(len(self.result(cutoff='2026-12-01')['monthly']),1)
    def test_contract_conflict(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'c.csv';p.write_text('生徒番号,契約区分\nS02,1:1\n',encoding='utf-8-sig');r=self.result(contracts=p);self.assertEqual(r['monthly'][0]['1:2分'],0);self.assertTrue(any('契約の矛盾' in x['確認事項'] for x in r['warnings']))
    def test_cp932(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'a.csv';p.write_bytes('講師名,時給\n講師A,1500\n'.encode('cp932'));self.assertEqual(read_csv(p,['講師名'])[0]['講師名'],'講師A')
    def test_excel(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'out.xlsx';export_excel(self.result(),p);w=load_workbook(p,read_only=True);self.assertEqual(w.sheetnames,['月別給与','日別勤務','授業枠','要確認','集計条件']);self.assertEqual(list(w['月別給与'].values)[1][-1],6200);w.close()
    def test_invalid_date(self):
        with self.assertRaises(ValueError):self.result(cutoff='2027-01-01')
if __name__=='__main__':unittest.main()
