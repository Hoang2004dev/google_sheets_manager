import unittest
from sheet_ops import *


def tab(name='1-1',i=1,index=0,rows=100,cols=9,merges=None):
    return {'sheetId':i,'title':name,'index':index,'gridProperties':{'rowCount':rows,'columnCount':cols},'merges':merges or []}


def data(*body): return [['MỤC LỤC'],['Hồ sơ'],['Năm'],list(HEADERS),*body]


class SheetTests(unittest.TestCase):
    def test_order(self):
        tabs=[tab(n,i,i) for i,n in enumerate(['10-2','MAU','2-1','1-1','20-1'])]
        req,names=sort_requests(tabs); self.assertEqual(names,['1-1','MAU','2-1','10-2','20-1'])
        ids=list(range(5))
        for r in req:
            p=r['updateSheetProperties']['properties']; j=ids.index(p['sheetId']); self.assertGreater(j,p['index']); ids.insert(p['index'],ids.pop(j))
        self.assertEqual([tabs[i]['title'] for i in ids],names)
    def test_selected_sort(self):
        tabs=[tab(n,i,i) for i,n in enumerate(['3-1','2-1','1-1'])]
        self.assertEqual(sort_requests(tabs,False,False,[0,2])[1],['1-1','2-1','3-1'])
    def test_header(self):
        self.assertEqual(header_match(data())[0],3)
        with self.assertRaises(ValueError): header_match([['STT'],['STT']])
    def test_folio(self):
        self.assertTrue(folio('11–09')[4]); self.assertFalse(folio('01-03')[4]); self.assertIsNone(folio('không rõ'))
    def test_keep_gap_and_h(self):
        raw=data(['','A','01/01/2020','D','','1'],[],[],[],['','','','','','','','H'])
        p=plan_form(tab(),raw,raw,{'trim':True}); self.assertEqual(p.status,'OK')
        deletes=[r['deleteDimension']['range'] for r in p.requests if 'deleteDimension' in r]
        self.assertEqual(len(deletes),1); self.assertEqual(deletes[0]['startIndex'],9); self.assertEqual(deletes[0]['dimension'],'ROWS')
    def test_default_no_delete(self):
        raw=data(['','A','01/01/2020','D','','1']); p=plan_form(tab(),raw,raw,{})
        self.assertFalse(any('deleteDimension' in r for r in p.requests))
    def test_delete_cols_opt_in(self):
        raw=data(['','A','01/01/2020','D','','1']); p=plan_form(tab(),raw,raw,{'delete_cols':True})
        self.assertTrue(any(r.get('deleteDimension',{}).get('range',{}).get('dimension')=='COLUMNS' for r in p.requests))
    def test_font_and_width(self):
        raw=data(['','A','01/01/2020','D','','1']); p=plan_form(tab(),raw,raw,{})
        fs=[r['repeatCell']['cell']['userEnteredFormat']['textFormat']['fontSize'] for r in p.requests if 'fontSize' in r.get('repeatCell',{}).get('cell',{}).get('userEnteredFormat',{}).get('textFormat',{})]; self.assertEqual(fs,[15])
        ws=[r['updateDimensionProperties']['properties']['pixelSize'] for r in p.requests if r.get('updateDimensionProperties',{}).get('range',{}).get('dimension')=='COLUMNS']; self.assertEqual(tuple(ws),WIDTHS)
    def test_folio_formula_and_range(self):
        raw=data(['','A','','','','1'],['','B','','','','4-6'],['=ROW()','C','','','','=7'],['','D','','','','11-09']); shown=[*raw[:6],['7','C','','','','7'],raw[-1]]
        p=plan_form(tab(),raw,shown,{})
        writes=[r['repeatCell'] for r in p.requests if r.get('repeatCell',{}).get('fields')=='userEnteredValue' and 'userEnteredValue' in r['repeatCell']['cell']]
        f=[(r['range']['startRowIndex'],r['cell']['userEnteredValue']) for r in writes if r['range']['startColumnIndex']==5]; self.assertEqual(f,[(4,{'stringValue':'01-03'})]); self.assertTrue(any('F đảo 1' in p.detail for _ in [0]))
        self.assertFalse(any(r['range']['startRowIndex']==6 and r['range']['startColumnIndex']==0 for r in writes))
    def test_skip_unsafe_top(self):
        raw=[['DỮ LIỆU'],*data(['','A'])]; self.assertEqual(plan_form(tab(),raw,raw,{}).status,'BỎ QUA')
    def test_merge_cross_boundary(self):
        raw=data(['','A']); p=plan_form(tab(merges=[dict(startRowIndex=0,endRowIndex=1,startColumnIndex=0,endColumnIndex=8)]),raw,raw,{})
        self.assertEqual(p.status,'BỎ QUA')
    def test_template_protected(self):
        raw=data(['','A']); self.assertEqual(plan_form(tab(),raw,raw,{}, {'id':1}).status,'BỎ QUA')
    def test_fill_literal(self):
        p=plan_fill(tab(),data(['','A'],[],['','B']),{'cell':'E5','text':'=001'}); a=p.requests[0]['repeatCell']; self.assertEqual(a['range']['endRowIndex'],7); self.assertEqual(a['cell']['userEnteredValue'],{'stringValue':'=001'})
    def test_scan_all_columns(self):
        raw=data(['','A','','','','','','[KHÔNG RÕ]'],['','B','','','','']); p=plan_scan(tab(),raw,raw); self.assertIn('F trống 2',p.detail); self.assertIn('không rõ / không có 1',p.detail); self.assertEqual(p.requests[-1]['updateSheetProperties']['properties']['tabColorStyle']['rgbColor'],RED)
    def test_scan_zero_not_blank(self):
        raw=data(['','A','','','',0]); self.assertIn('F trống 0',plan_scan(tab(),raw,raw).detail)

if __name__=='__main__': unittest.main()
