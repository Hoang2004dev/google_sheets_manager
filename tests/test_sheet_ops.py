import unittest
from sheet_ops import *


def tab(name='1-1',i=1,index=0,rows=100,cols=9,merges=None):
    return {'sheetId':i,'title':name,'index':index,'gridProperties':{'rowCount':rows,'columnCount':cols},'merges':merges or []}


def data(*body): return [['MỤC LỤC'],['Hồ sơ'],['Năm'],list(HEADERS),*body]


def column_changes(plan):
    return [r for r in plan.requests
            if r.get('deleteDimension', {}).get('range', {}).get('dimension') == 'COLUMNS'
            or r.get('updateDimensionProperties', {}).get('fields') == 'hiddenByUser']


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
    def test_legacy_options_without_delete_preserve_columns(self):
        raw=data(['','A','01/01/2020','D','','1']); p=plan_form(tab(),raw,raw,{'delete_cols':False})
        self.assertEqual(column_changes(p), [])
    def test_legacy_options_with_delete_keep_original_boundary(self):
        raw=data(['','A','01/01/2020','D','','1']); p=plan_form(tab(),raw,raw,{'delete_cols':True})
        self.assertEqual(column_changes(p), [{'deleteDimension': {'range': {
            'sheetId': 1, 'dimension': 'COLUMNS', 'startIndex': 7, 'endIndex': 9,
        }}}])
    def test_form_deletes_from_k_then_hides_h_through_j(self):
        raw = data(['', 'A', '', '', '', '1', '', 'H', 'I', 'J', 'K'])
        options = {}
        plan = plan_form(tab(cols=12), raw, raw, options)
        self.assertEqual(column_changes(plan), [
            {'deleteDimension': {'range': {'sheetId': 1, 'dimension': 'COLUMNS', 'startIndex': 10, 'endIndex': 12}}},
            {'updateDimensionProperties': {
                'range': {'sheetId': 1, 'dimension': 'COLUMNS', 'startIndex': 7, 'endIndex': 10},
                'properties': {'hiddenByUser': True}, 'fields': 'hiddenByUser',
            }},
        ])
        self.assertIn('xóa 2 cột từ K; ẩn 3 cột từ H', plan.detail)
        short_raw = data(['', 'A'])
        short_plan = plan_form(tab(cols=9), short_raw, short_raw, options)
        self.assertEqual(column_changes(short_plan), [{'updateDimensionProperties': {
            'range': {'sheetId': 1, 'dimension': 'COLUMNS', 'startIndex': 7, 'endIndex': 9},
            'properties': {'hiddenByUser': True}, 'fields': 'hiddenByUser',
        }}])
        self.assertEqual(column_changes(plan_form(tab(cols=7), short_raw, short_raw, options)), [])
    def test_form_custom_column_ranges(self):
        raw = data(['', 'A'])
        hide_only = plan_form(tab(), raw, raw, {'delete_from': '', 'hide_from': ' i '})
        self.assertEqual(column_changes(hide_only)[0]['updateDimensionProperties']['range']['startIndex'], 8)
        deleted = plan_form(tab(cols=30), raw, raw, {'delete_from': 'AA', 'hide_from': 'AB'})
        self.assertEqual(column_changes(deleted), [{'deleteDimension': {'range': {
            'sheetId': 1, 'dimension': 'COLUMNS', 'startIndex': 26, 'endIndex': 30,
        }}}])
        with self.assertRaisesRegex(ValueError, 'H đến ZZZ'):
            plan_form(tab(), raw, raw, {'delete_from': 'G'})
    def test_font_and_width(self):
        raw=data(['','A','01/01/2020','D','','1']); p=plan_form(tab(),raw,raw,{})
        fs=[r['repeatCell']['cell']['userEnteredFormat']['textFormat']['fontSize'] for r in p.requests if 'fontSize' in r.get('repeatCell',{}).get('cell',{}).get('userEnteredFormat',{}).get('textFormat',{})]; self.assertEqual(fs,[15])
        ws = [r['updateDimensionProperties']['properties']['pixelSize'] for r in p.requests
              if r.get('updateDimensionProperties', {}).get('fields') == 'pixelSize'
              and r['updateDimensionProperties']['range']['dimension'] == 'COLUMNS']
        self.assertEqual(tuple(ws), WIDTHS)
    def test_normalization_sets_black_text_on_the_whole_tab(self):
        raw = data(['', 'A', '', '', '', '', '', 'H', '', 'J', 'K'])
        target = tab(cols=12)
        color_field = 'userEnteredFormat.textFormat.foregroundColorStyle'
        plan = plan_form(target, raw, raw, {})
        color_writes = [r['repeatCell'] for r in plan.requests if 'repeatCell' in r
                        and color_field in r['repeatCell']['fields'].split(',')]
        self.assertEqual(len(color_writes), 1)
        request = color_writes[0]
        self.assertEqual(request['range'], {'sheetId': 1})
        self.assertEqual(set(request['fields'].split(',')),
                         {color_field, 'userEnteredFormat.textFormat.foregroundColor'})
        self.assertEqual(request['cell']['userEnteredFormat']['textFormat'], {
            'foregroundColor': {'red': 0, 'green': 0, 'blue': 0},
            'foregroundColorStyle': {'rgbColor': {'red': 0, 'green': 0, 'blue': 0}},
        })
        cut = next(i for i, r in enumerate(plan.requests) if 'deleteDimension' in r)
        self.assertLess(cut, plan.requests.index({'repeatCell': request}))

        template = {'id': 2, 'formats': [[{}] * 7 for _ in range(5)]}
        template['formats'][4][0] = {'textFormat': {'foregroundColorStyle': {'rgbColor': RED}}}
        template_plan = plan_form(target, raw, raw, {}, template)
        self.assertNotIn(color_field, [field for r in template_plan.requests if 'repeatCell' in r
                                       for field in r['repeatCell']['fields'].split(',')])
    def test_normalization_sets_black_in_rich_text_and_conditional_rules(self):
        raw = data(['', 'A'])
        runs = [{'startIndex': 0, 'format': {'foregroundColor': RED, 'italic': True}},
                {'startIndex': 1, 'format': {'link': {'uri': 'https://example.com'}, 'underline': False}}]
        rule = {
            'ranges': [rng(1, 4, 20, 1, 2)],
            'booleanRule': {'condition': {'type': 'NOT_BLANK'}, 'format': {
                'textFormat': {'foregroundColorStyle': {'themeColor': 'ACCENT1'}, 'bold': True},
                'backgroundColorStyle': {'rgbColor': YELLOW},
            }},
        }
        styles = {'conditionalFormats': [{'ranges': [], 'gradientRule': {}}, rule], 'data': [{
            'startRow': 4, 'startColumn': 1, 'rowData': [{'values': [{'textFormatRuns': runs}]}],
        }]}
        plan = plan_form(tab(cols=12), raw, raw, {}, text_styles=styles)
        cut = next(i for i, r in enumerate(plan.requests) if 'deleteDimension' in r)
        rule_write, = [r['updateConditionalFormatRule'] for r in plan.requests[:cut]
                       if 'updateConditionalFormatRule' in r]
        self.assertEqual(rule_write['index'], 1)
        self.assertEqual(rule_write['rule']['ranges'], rule['ranges'])
        self.assertEqual(rule_write['rule']['booleanRule'], {
            'condition': {'type': 'NOT_BLANK'}, 'format': {
                'textFormat': {'foregroundColorStyle': {'rgbColor': BLACK}, 'bold': True},
                'backgroundColorStyle': {'rgbColor': YELLOW},
            },
        })
        cell_write, = [r['updateCells'] for r in plan.requests[:cut] if 'updateCells' in r]
        self.assertEqual(cell_write, {
            'fields': 'textFormatRuns', 'start': {'sheetId': 1, 'rowIndex': 4, 'columnIndex': 1},
            'rows': [{'values': [{'textFormatRuns': [
                {'startIndex': 0, 'format': {'foregroundColorStyle': {'rgbColor': BLACK}, 'italic': True}},
                {'startIndex': 1, 'format': {'foregroundColorStyle': {'rgbColor': BLACK},
                                             'link': {'uri': 'https://example.com'}, 'underline': False}},
            ]}]}],
        })
        self.assertEqual(runs[0]['format']['foregroundColor'], RED)
    def test_folio_formula_and_range(self):
        raw=data(['','A','','','','1'],['','B','','','','4-6'],['=ROW()','C','','','','=7'],['','D','','','','11-09']); shown=[*raw[:6],['7','C','','','','7'],raw[-1]]
        p=plan_form(tab(),raw,shown,{})
        writes=[r['repeatCell'] for r in p.requests if r.get('repeatCell',{}).get('fields')=='userEnteredValue' and 'userEnteredValue' in r['repeatCell']['cell']]
        f=[(r['range']['startRowIndex'],r['cell']['userEnteredValue']) for r in writes if r['range']['startColumnIndex']==5]; self.assertEqual(f,[(4,{'stringValue':'01-03'})]); self.assertTrue(any('F đảo 1' in p.detail for _ in [0]))
        self.assertFalse(any(r['range']['startRowIndex']==6 and r['range']['startColumnIndex']==0 for r in writes))
    def test_skip_unsafe_top(self):
        raw=[['DỮ LIỆU'],*data(['','A'])]; self.assertEqual(plan_form(tab(),raw,raw,{}).status,'BỎ QUA')
    def test_form_unmerges_wide_titles_before_deleting_columns(self):
        raw = data(['', 'A'])
        raw[3] = list(HEADERS[:6])
        merges = [rng(1, 0, 1, 0, 8), rng(1, 1, 2, 0, 12), rng(1, 3, 4, 5, 9)]
        plan = plan_form(tab(cols=12, merges=merges), raw, raw, {})
        self.assertEqual(plan.status, 'OK')
        delete_index = next(i for i, r in enumerate(plan.requests) if 'deleteDimension' in r)
        unmerged = [r['unmergeCells']['range'] for r in plan.requests[:delete_index] if 'unmergeCells' in r]
        self.assertEqual(unmerged, merges)
        self.assertEqual([r['mergeCells'] for r in plan.requests if 'mergeCells' in r], [
            {'range': rng(1, 0, 3, 0, 7), 'mergeType': 'MERGE_ROWS'},
        ])
    def test_form_unmerges_title_spanning_lower_rows_before_moving_title(self):
        raw = [[], *data(['', 'A'])]
        raw[4] = list(HEADERS[:6])
        title_merge = rng(1, 3, 6, 6, 9)
        plan = plan_form(tab(merges=[title_merge]), raw, raw, {})
        self.assertEqual(plan.status, 'OK')
        self.assertLess(plan.requests.index({'unmergeCells': {'range': title_merge}}),
                        plan.requests.index(dim(1, 'ROWS', 0, 1)))
        self.assertIn({'mergeCells': {'range': rng(1, 0, 3, 0, 7), 'mergeType': 'MERGE_ROWS'}}, plan.requests)
    def test_form_skips_merge_crossing_custom_deletion_boundary(self):
        raw = data(['', 'A'])
        merge = dict(startRowIndex=4, endRowIndex=5, startColumnIndex=8, endColumnIndex=11)
        target = tab(cols=12, merges=[merge])
        self.assertEqual(plan_form(target, raw, raw, {'delete_from': 'K', 'hide_from': 'H'}).status, 'BỎ QUA')
        self.assertEqual(plan_form(target, raw, raw, {'delete_from': 'L', 'hide_from': 'J'}).status, 'OK')
    def test_template_protected(self):
        raw=data(['','A']); self.assertEqual(plan_form(tab(),raw,raw,{}, {'id':1}).status,'BỎ QUA')
    def test_fill_literal(self):
        p=plan_fill(tab(),data(['','A'],[],['','B']),{'cell':'E5','text':'=001'}); a=p.requests[0]['repeatCell']; self.assertEqual(a['range']['endRowIndex'],7); self.assertEqual(a['cell']['userEnteredValue'],{'stringValue':'=001'})
    def test_clear_column_matches_first_word_and_calculated_text(self):
        entered_cells = [
            {'userEnteredValue': {'stringValue': 'Xóa'}},
            {'userEnteredValue': {'stringValue': unicodedata.normalize('NFD', '  KHUYẾT hồ sơ')}},
            {},
            {'userEnteredValue': {'formulaValue': '="Khuyết: tài liệu"'},
             'effectiveValue': {'stringValue': 'Khuyết: tài liệu'}},
            {'userEnteredValue': {'formulaValue': '=""'}, 'effectiveValue': {'stringValue': ''}},
            {'userEnteredValue': {'numberValue': 0}},
            {'userEnteredValue': {'stringValue': 'Chưa khuyết'}},
            {'userEnteredValue': {'stringValue': 'khuyết123'}},
            {'effectiveValue': {'stringValue': 'Kết quả công thức ở ô khác'}},
            {'userEnteredValue': {'stringValue': '  '}},
        ]
        grid = {'startRow': 4, 'startColumn': 6, 'rowData': [{'values': [value]} for value in entered_cells]}
        plan = plan_clear_column(tab(), grid, {'cell': 'G5', 'keep_khuyet': True})
        self.assertEqual(plan.requests, [
            {'updateCells': {'range': rng(1, first, end, 6, 7), 'fields': 'userEnteredValue'}}
            for first, end in ((4, 5), (8, 12), (13, 14))
        ])
        self.assertIn('xóa 6 ô, giữ 2 ô', plan.detail)
        clear_all = plan_clear_column(tab(), grid, {'cell': 'G5'})
        self.assertEqual([r['updateCells']['range'] for r in clear_all.requests], [
            rng(1, 4, 6, 6, 7), rng(1, 7, 12, 6, 7), rng(1, 13, 14, 6, 7),
        ])
    def test_clear_column_empty_or_outside_grid(self):
        self.assertEqual(plan_clear_column(tab(), {}, {'cell': 'G5'}).requests, [])
        self.assertEqual(plan_clear_column(tab(cols=6), {}, {'cell': 'G5'}).status, 'BỎ QUA')
        self.assertEqual(plan_clear_column(tab(rows=4), {}, {'cell': 'G5'}).status, 'BỎ QUA')
    def test_scan_all_columns(self):
        raw=data(['','A','','','','','','[KHÔNG RÕ]'],['','B','','','','']); p=plan_scan(tab(),raw,raw); self.assertIn('F trống 2',p.detail); self.assertIn('không rõ / không có 1',p.detail); self.assertEqual(p.requests[-1]['updateSheetProperties']['properties']['tabColorStyle']['rgbColor'],RED)
    def test_scan_zero_not_blank(self):
        raw=data(['','A','','','',0]); self.assertIn('F trống 0',plan_scan(tab(),raw,raw).detail)

if __name__=='__main__': unittest.main()
