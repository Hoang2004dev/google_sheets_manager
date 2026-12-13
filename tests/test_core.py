import tempfile
import unittest
import sys
from pathlib import Path
from unittest.mock import patch
from openpyxl import Workbook
from core import spreadsheet_id, scan, classify, title, key, unique_title, rename_requests, natural, signature, native_sheet_names
from google_service import GoogleService

class CoreTests(unittest.TestCase):
    def workbook(self, path, sheets=('Sheet1',)):
        path.parent.mkdir(parents=True, exist_ok=True)
        w=Workbook(); w.active.title=sheets[0]; w.active['A1']='MỤC LỤC VĂN BẢN'
        for name in sheets[1:]: w.create_sheet(name)
        w.save(path); w.close()
    def test_link(self):
        self.assertEqual(spreadsheet_id('https://docs.google.com/spreadsheets/d/Ab_12-34/edit#gid=3'),'Ab_12-34')
        self.assertEqual(spreadsheet_id('https://docs.google.com/spreadsheets/u/0/d/Ab_12-34/edit'),'Ab_12-34')
        with self.assertRaises(ValueError): spreadsheet_id('https://evil.example/spreadsheets/d/Ab_12-34/edit')
    def test_natural(self):
        self.assertEqual(sorted(['1-10','1-2','1-1'],key=natural),['1-1','1-2','1-10'])
    def test_scan(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d); self.workbook(p/'1-10.xlsx'); self.workbook(p/'1-2.xlsx'); self.workbook(p/'sub'/'2-3.xlsx'); self.workbook(p/'~$ignore.xlsx'); (p/'bad.xlsx').write_text('not excel')
            es=scan(p,False,False); self.assertEqual([x.path.name for x in es],['1-2.xlsx','1-10.xlsx','bad.xlsx']); self.assertTrue(es[2].error)
            classify(es,{'1-2':{'title':'1-2'}},True); self.assertEqual([x.status for x in es],['Đã có','Chưa có','Lỗi file'])
            self.assertEqual(len(scan(p,True,False)),4)
    def test_duplicates(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d); self.workbook(p/'a'/'1-2.xlsx'); self.workbook(p/'b'/'1-2.xlsx'); es=scan(p,True,False); classify(es,{},True); self.assertTrue(all(e.status=='Trùng nội bộ' for e in es))
    def test_multiple(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d); self.workbook(p/'a.xlsx',('first','second')); e=scan(p,False,True)[0]
            self.assertEqual(e.targets,[('first','a - first'),('second','a - second')]); classify([e],{'a - first':{'title':'a - first'}},True); self.assertEqual(e.status,'Có một phần')
    def test_first_visible(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'1-1.xlsx'; w=Workbook(); w.active.sheet_state='hidden'; w.create_sheet('visible'); w.save(p); w.close(); self.assertEqual(scan(p.parent,False,False)[0].targets,[('visible','1-1')])
    def test_native_scan_matches_compatibility_reader(self):
        binary = Path(__file__).resolve().parents[1] / 'native' / 'target' / 'release'
        binary /= 'excel-scan.exe' if sys.platform == 'win32' else 'excel-scan'
        if not binary.is_file():
            self.skipTest('Build the Rust scanner to exercise the native scan')
        with tempfile.TemporaryDirectory() as d:
            folder = Path(d)
            path = folder / 'Hồ sơ 1-2.XLSX'
            workbook = Workbook()
            workbook.active.sheet_state = 'hidden'
            workbook.create_sheet('Văn bản')
            workbook.create_sheet('Nội bộ').sheet_state = 'veryHidden'
            workbook.create_sheet('Tài liệu')
            workbook.save(path)
            workbook.close()
            macro = folder / '1-3.xlsm'
            macro.write_bytes(path.read_bytes())
            corrupt = folder / '1-4.xlsx'
            corrupt.write_bytes(b'invalid workbook')
            self.assertEqual(native_sheet_names([path, macro, corrupt]), {
                path: ['Văn bản', 'Tài liệu'], macro: ['Văn bản', 'Tài liệu'],
            })
            native = scan(folder, False, True)
            with patch('core.native_sheet_names', return_value={}):
                self.assertEqual(native, scan(folder, False, True))
    def test_offline(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d); self.workbook(p/'1-1.xlsx'); es=scan(p,False,False); classify(es,{},False); self.assertEqual(es[0].status,'Chưa đối chiếu')
    def test_unique(self):
        self.assertEqual(unique_title('A',{'a','a (2)'}),'A (3)'); self.assertLessEqual(len(unique_title('a'*100,{'a'*100})),100)
    def test_replace_atomic(self):
        r,actual,bak=rename_requests(3,'1-2',{'sheetId':2,'title':'1-2'},{'1-2'},'backup','20261201-010000'); self.assertEqual(len(r),2); self.assertEqual(r[0]['updateSheetProperties']['properties']['sheetId'],2); self.assertEqual(r[1]['updateSheetProperties']['properties']['sheetId'],3); self.assertEqual(actual,'1-2'); self.assertNotEqual(bak,actual); self.assertFalse(any('deleteSheet' in x for x in r))
    def test_skip_guard(self):
        with self.assertRaises(ValueError): rename_requests(3,'a',{'sheetId':2,'title':'a'},{'a'},'skip','now')
    def test_rename(self):
        r,actual,bak=rename_requests(3,'a',{'sheetId':2,'title':'a'},{'a','a (2)'},'rename','now'); self.assertEqual(actual,'a (3)'); self.assertIsNone(bak); self.assertEqual(len(r),1)

class FakeRequest:
    def __init__(self, value): self.value=value; self.retries=None
    def execute(self,num_retries): self.retries=num_retries; return self.value

class ServiceTests(unittest.TestCase):
    def test_no_blind_retry_write(self):
        s=GoogleService(None,None); r=FakeRequest({'ok':True}); self.assertEqual(s.write(r),{'ok':True}); self.assertEqual(r.retries,0)
    def test_readonly_access(self):
        class Drive:
            def files(self): return self
            def get(self,**kwargs): return FakeRequest({'capabilities':{'canEdit':False}})
        s=GoogleService(None,Drive()); s.metadata=lambda sid:('Test',{})
        self.assertFalse(s.access('id')[2])
    def test_unknown_permission(self):
        class Drive:
            def files(self): raise RuntimeError('403')
        s=GoogleService(None,Drive()); s.metadata=lambda sid:('Test',{})
        self.assertFalse(s.access('id')[2]); self.assertIn('chưa xác minh',s.access('id')[3])

if __name__=='__main__': unittest.main()
