from __future__ import annotations
import json
import time
import unicodedata
from itertools import zip_longest
from pathlib import Path
from datetime import datetime
from platform_support import private_write
from folio_tools import plan_folios
from record_checks import plan_authors, plan_dates, plan_symbol_numbers
from sheet_ops import (Plan, RED, REPORT, cell_in_grid, column_cells, column_index, consecutive_rows,
                       fmt, header_match, parse_cell, plan_attachment_codes, plan_clear_column, plan_fill,
                       plan_form, plan_scan, row_has, sort_requests, unfreeze)


def status(exc): return getattr(getattr(exc,'resp',None),'status',None)


def quota(exc):
    return status(exc)==429 or (status(exc)==403 and any(x in str(exc).lower() for x in ('ratelimit','rate limit','quota','resource_exhausted')))


class Stopped(Exception): pass


class SheetRunner:
    def __init__(self, service, sid, stop, log, progress):
        self.service=service; self.sid=sid; self.stop=stop; self.log=log; self.progress=progress
        self.api=service.sheets.spreadsheets(); self.read_at=0.0

    def check(self):
        if self.stop.is_set(): raise Stopped()

    def read(self, request):
        for attempt in range(5):
            self.check()
            if self.stop.wait(max(0,1.15-(time.monotonic()-self.read_at))): raise Stopped()
            self.read_at=time.monotonic()
            try: return request.execute(num_retries=0)
            except Exception as e:
                if not (quota(e) or status(e) in (500,502,503,504)) or attempt==4: raise
                self.log('API đọc bận; tự thử lại sau 65 giây.' if quota(e) else 'API đọc lỗi tạm thời; thử lại.')
                if self.stop.wait(65 if quota(e) else 2**attempt): raise Stopped()

    def write(self, requests):
        if not requests: return
        for attempt in range(5):
            self.check()
            try:
                return self.service.write(self.api.batchUpdate(spreadsheetId=self.sid,body={'requests':requests,'includeSpreadsheetInResponse':False}))
            except Exception as e:
                if not quota(e) or attempt==4: raise
                self.log('Quota ghi API: chờ 65 giây rồi tiếp tục.')
                if self.stop.wait(65): raise Stopped()

    def meta(self):
        data=self.read(self.api.get(spreadsheetId=self.sid,fields='sheets(properties(sheetId,title,index,sheetType,hidden,gridProperties),merges)'))
        return {s['properties']['sheetId']:{**s['properties'],'merges':s.get('merges',[])} for s in data.get('sheets',[])}

    @staticmethod
    def quote(p): return "'"+p['title'].replace("'","''")+"'"

    def values(self, tabs, render):
        if not tabs: return {}
        response=self.read(self.api.values().batchGet(spreadsheetId=self.sid,ranges=[self.quote(p) for p in tabs],valueRenderOption=render))
        data=response.get('valueRanges',[])
        if len(data)!=len(tabs): raise RuntimeError('API trả sai số vùng; dừng để tránh nhầm sheet')
        return {p['sheetId']:v.get('values',[]) for p,v in zip(tabs,data)}

    def paired_columns(self, tabs, indexes, first_row):
        expected = [(p['sheetId'], col) for p in tabs for col in indexes]
        if not expected:
            return {}
        filters = [{'gridRange': {'sheetId': gid, 'startRowIndex': first_row - 1,
                                  'startColumnIndex': col, 'endColumnIndex': col + 1}} for gid, col in expected]
        result = self.read(self.api.values().batchGetByDataFilter(
            spreadsheetId=self.sid, body={'dataFilters': filters, 'majorDimension': 'COLUMNS',
                                          'valueRenderOption': 'FORMATTED_VALUE'},
            fields='valueRanges(dataFilters(gridRange),valueRange(values))'))
        data = {}
        for match in result.get('valueRanges', []):
            values = match.get('valueRange', {}).get('values') or [[]]
            for target in match['dataFilters']:
                grid = target['gridRange']
                data[grid.get('sheetId', 0), grid.get('startColumnIndex', 0)] = values[0]
        if data.keys() != set(expected):
            raise RuntimeError('API trả thiếu hoặc sai cột cần đối chiếu.')
        return data

    def report_tabs(self, ids, first_row, column, skipped):
        meta = self.meta()
        for offset in range(0, len(ids), 10):
            self.check()
            chunk = ids[offset:offset + 10]
            tabs = []
            for gid in chunk:
                tab = meta.get(gid)
                if not tab or tab.get('sheetType', 'GRID') != 'GRID' or tab['title'] == REPORT:
                    skipped.append((tab['title'] if tab else str(gid), 'Tab đã mất, là báo cáo hoặc không phải lưới.'))
                elif not cell_in_grid(tab, first_row - 1, column):
                    skipped.append((tab['title'], 'Cột hoặc hàng bắt đầu nằm ngoài tab.'))
                else:
                    tabs.append(tab)
            yield tabs
            done = offset + len(chunk)
            self.progress(done, len(ids), f'{done}/{len(ids)} tab')
        self.check()

    def find_duplicates(self, ids, columns, first_row):
        indexes = [column_index(col) for col in columns]
        groups = {}
        skipped = []
        for tabs in self.report_tabs(ids, first_row, max(indexes), skipped):
            data = self.paired_columns(tabs, indexes, first_row)
            for tab in tabs:
                self.check()
                gid = tab['sheetId']
                left, right = (data[gid, col] for col in indexes)
                for row, pair in enumerate(zip_longest(left, right, fillvalue=''), start=first_row):
                    first, second = map(str, pair)
                    if first.strip() or second.strip():
                        match = tuple(unicodedata.normalize('NFC', text).casefold() for text in (first, second))
                        groups.setdefault(match, []).append((gid, tab['title'], row, first, second))
        return [group for group in groups.values() if len(group) > 1], skipped

    def find_author_issues(self, ids, address, phrase):
        first, column = parse_cell(address)
        letters = address.strip().upper().replace('$', '').rstrip('0123456789')
        phrase = phrase.strip()
        if not phrase:
            raise ValueError('Nhập tên xã hoặc cụm từ cần tìm.')
        expected = unicodedata.normalize('NFC', phrase).casefold()
        issues = []
        skipped = []
        for tabs in self.report_tabs(ids, first + 1, column, skipped):
            raw = self.values(tabs, 'FORMULA')
            grids = self.column_data(tabs, address, 'formattedValue')
            for tab in tabs:
                self.check()
                gid = tab['sheetId']
                rows = raw[gid]
                end = next((r + 1 for r in reversed(range(first, len(rows))) if row_has(rows[r])), first)
                shown = dict(column_cells(grids[gid], first, column))
                for row in range(first, end):
                    value = shown.get(row, {}).get('formattedValue', '')
                    if expected not in unicodedata.normalize('NFC', value).casefold():
                        reason = f'Thiếu cụm từ “{phrase}”.' if value.strip() else 'Ô tác giả trống.'
                        issues.append((gid, tab['title'], f'{letters}{row + 1}', value, reason))
        return issues, skipped

    def highlight_rows(self, rows_by_tab, column=None):
        ranges = []
        for gid, rows in rows_by_tab.items():
            for block in consecutive_rows(sorted(rows)):
                area = {'sheetId': gid, 'startRowIndex': block[0] - 1, 'endRowIndex': block[-1]}
                if column is not None:
                    area.update(startColumnIndex=column, endColumnIndex=column + 1)
                ranges.append(area)

        written = 0
        total = sum(len(rows) for rows in rows_by_tab.values())
        unit = 'dòng' if column is None else 'ô'
        for offset in range(0, len(ranges), 1200):
            batch = ranges[offset:offset + 1200]
            requests = [fmt(area, {'backgroundColorStyle': {'rgbColor': RED}}, ['backgroundColorStyle'])
                        for area in batch]
            try:
                self.write(requests)
            except Stopped:
                break
            except Exception as exc:
                raise RuntimeError(f'Đã xác nhận tô đỏ {written}/{total} {unit}. Lỗi khi ghi lô tiếp theo: {exc}') from exc
            written += sum(area['endRowIndex'] - area['startRowIndex'] for area in batch)
            self.progress(written, total, f'Đã tô đỏ {written}/{total} {unit}')
        return written

    def column_data(self, tabs, address, fields):
        if not tabs:
            return {}
        address = address.strip().upper().replace('$', '')
        column = address.rstrip('0123456789')
        ranges = [f'{self.quote(p)}!{address}:{column}' for p in tabs]
        response = self.read(self.api.get(
            spreadsheetId=self.sid, ranges=ranges,
            fields=f'sheets(properties(sheetId),data(startRow,startColumn,rowData(values({fields}))))',
        ))
        grids = {s['properties']['sheetId']: (s.get('data') or [{}])[0] for s in response.get('sheets', [])}
        if grids.keys() != {p['sheetId'] for p in tabs}:
            raise RuntimeError('API trả sai danh sách tab khi đọc dữ liệu cột')
        return grids

    def form_text_styles(self, tabs, raw):
        from openpyxl.utils.cell import get_column_letter

        ranges = {}
        for tab in tabs:
            sheet_id = tab['sheetId']
            rows = raw[sheet_id]
            width = max(map(len, rows), default=0)
            if width:
                ranges[sheet_id] = f'{self.quote(tab)}!A1:{get_column_letter(width)}{len(rows)}'
        if not ranges:
            return {}
        response = self.read(self.api.get(
            spreadsheetId=self.sid, ranges=list(ranges.values()),
            fields=('sheets(properties(sheetId),conditionalFormats,'
                    'data(startRow,startColumn,rowData(values(textFormatRuns))))'),
        ))
        styles = {s['properties']['sheetId']: s for s in response.get('sheets', [])}
        if styles.keys() != ranges.keys():
            raise RuntimeError('API trả sai danh sách tab khi đọc màu chữ')
        return styles

    def template(self,p):
        if p.get('sheetType','GRID')!='GRID' or p['gridProperties']['columnCount']<7: raise ValueError('Sheet mẫu không hợp lệ')
        i=p['sheetId']; shown=self.values([p],'FORMATTED_VALUE')[i]; h,_=header_match(shown)
        if h<3: raise ValueError('Mẫu cần 3 dòng trên tiêu đề')
        body=next((r for r in range(h+1,len(shown)) if row_has(shown[r])),h+1)
        if body>=p['gridProperties']['rowCount']: raise ValueError('Mẫu thiếu dòng thân')
        q=self.quote(p)+'!'; data=self.read(self.api.get(spreadsheetId=self.sid,ranges=[q+f'A{h-2}:G{h+1}',q+f'A{body+1}:G{body+1}'],fields='sheets(properties(sheetId),data(startRow,rowData(values(userEnteredFormat))) )'.replace(' ','')))
        rows={}
        for s in data.get('sheets',[]):
            if s['properties']['sheetId']!=i: continue
            for grid in s.get('data',[]):
                for k,r in enumerate(grid.get('rowData',[])): rows[grid.get('startRow',0)+k]=r.get('values',[])
        formats=[]
        for r in (h-3,h-2,h-1,h,body):
            cells=rows.get(r,[]); formats.append([cells[k].get('userEnteredFormat',{}) if k<len(cells) else {} for k in range(7)])
        return {'id':i,'formats':formats}

    def run(self, job, path, preview=False):
        path=Path(path)
        def save():
            if preview: return
            private_write(path, json.dumps(job,ensure_ascii=False,indent=2))
        def result(p, state=None):
            job['results'][str(p.id)]={'name':p.name,'status':state or p.status,'detail':p.detail}
            if p.issues:
                job['results'][str(p.id)]['issues'] = p.issues
            self.log(f'{state or p.status} | {p.name} | {p.detail}')
        if job.get('pending'): raise RuntimeError('Lượt trước chưa xác nhận ghi. Kiểm tra Google Sheets trước khi tạo lượt mới; không tự chạy lại.')
        if not preview: save()
        mode=job['mode']; opt=job['options']; ids=job['ids']; total=len(ids)
        try:
            meta=self.meta()
            column_start = parse_cell(opt['cell']) if mode in ('clear', 'attachment_codes', 'folios', 'symbols', 'dates') else None
            template=self.template(meta[opt['template']]) if mode=='form' and opt.get('template') is not None else None
            if mode=='sort':
                req,names=sort_requests(list(meta.values()),opt.get('descending',False),opt.get('records_only',True),ids)
                self.log('Thứ tự mới: '+', '.join(names)); self.log(f'{len(req)} thao tác di chuyển.')
                if len(req)>1200 or len(json.dumps(req).encode())>1800000: raise ValueError('Quá nhiều thao tác sắp xếp cho một lô an toàn.')
                if not preview and req:
                    job['pending']=['sort']; save()
                    try: self.write(req)
                    except Stopped: job['pending']=[]; save(); raise
                    except Exception as e:
                        if status(e) in (400,403,404,429): job['pending']=[]; save()
                        raise
                    job['pending']=[]; job['index']=total; save()
                else: job['index']=total; save()
                if job['index']==total:
                    for i in ids:
                        if i in meta: job['results'][str(i)]={'name':meta[i]['title'],'status':'DỰ KIẾN' if preview else 'OK','detail':'Sắp xếp thứ tự tab'}
                    save(); self.progress(total,total,f'{total}/{total} tab')
                return job
            def commit(plans):
                self.check()
                pending=[p for p in plans if p.requests]
                if pending and not preview:
                    job['pending']=[p.id for p in pending]; save()
                    try: self.write([r for p in pending for r in p.requests])
                    except Stopped: job['pending']=[]; save(); raise
                    except Exception as e:
                        if status(e) not in (400,403,404,429):
                            raise RuntimeError('Không xác nhận được ghi API; kiểm tra các ID pending trong checkpoint. '+str(e)) from e
                        job['pending']=[]; save()
                        if quota(e): raise
                        if len(plans)>1:
                            middle=len(plans)//2; commit(plans[:middle]); commit(plans[middle:]); return
                        plans[0].status='LỖI'; plans[0].detail=str(e)
                for p in plans: result(p,'DỰ KIẾN' if preview and p.status=='OK' else None)
                job['index']+=len(plans); job['pending']=[]; save(); self.progress(job['index'],total,f'{job["index"]}/{total} tab')
            while job['index']<total:
                self.check(); start=job['index']; chunk=ids[start:start+min(10,opt.get('batch',100))]
                tabs=[meta[i] for i in chunk if i in meta and meta[i].get('sheetType','GRID')=='GRID' and meta[i]['title']!=REPORT]
                raw=self.values(tabs,'FORMULA') if mode in ('form','fill','scan') else {}
                shown=self.values(tabs,'FORMATTED_VALUE') if mode in ('form','scan') else {}
                form_styles = self.form_text_styles(tabs, raw) if mode == 'form' and template is None else {}
                if column_start is not None:
                    targets = [p for p in tabs if cell_in_grid(p, *column_start)]
                    fields = 'userEnteredValue'
                    if mode in ('folios', 'symbols', 'dates'):
                        raw = self.values(targets, 'FORMULA')
                        fields += ',effectiveValue,formattedValue,effectiveFormat(numberFormat(type))'
                    elif mode == 'attachment_codes':
                        fields += ',formattedValue,effectiveFormat(numberFormat(type))'
                        if opt.get('highlight_blanks'):
                            raw = self.values(targets, 'FORMULA')
                            fields += ',effectiveValue'
                    elif opt.get('keep_khuyet'):
                        fields += ',effectiveValue'
                    column_grids = self.column_data(targets, opt['cell'], fields)
                if mode == 'audit':
                    checks = opt.get('checks', {})
                    audit_planners = (
                        ('symbols', 'Số, ký hiệu', plan_symbol_numbers),
                        ('dates', 'Ngày tháng', plan_dates),
                        ('folios', 'Số tờ', plan_folios),
                        ('attachment_codes', 'Mã kèm theo', plan_attachment_codes),
                        ('authors', 'Tác giả khác xã', plan_authors),
                    )
                    active_column_checks = [(k, label, fn, checks[k]) for k, label, fn in audit_planners if k in checks]
                    if active_column_checks:
                        raw = self.values(tabs, 'FORMULA')
                    audit_grids = {}
                    for key, _, _, cfg in active_column_checks:
                        start = parse_cell(cfg['cell'])
                        targets = [p for p in tabs if cell_in_grid(p, *start)]
                        fields = 'userEnteredValue,effectiveValue,formattedValue,effectiveFormat(numberFormat(type))'
                        audit_grids[key] = self.column_data(targets, cfg['cell'], fields)
                plans=[]; count=0; size=0
                for i in chunk:
                    p=meta.get(i); name=p['title'] if p else str(i)
                    try:
                        if p not in tabs: plan=Plan(i,name,'Tab mất/không phải lưới/báo cáo',[],'BỎ QUA')
                        elif mode=='audit':
                            if not active_column_checks:
                                plan = Plan(i, name, 'Chờ kiểm tra trùng thừa', [])
                            else:
                                requests = []; issues = []; details = []; statuses = []
                                for key, label, fn, cfg in active_column_checks:
                                    sub = fn(p, audit_grids[key].get(i, {}), cfg, raw.get(i, []))
                                    statuses.append(sub.status)
                                    details.append(f'{label}: {sub.detail}')
                                    requests.extend(sub.requests)
                                    for issue in sub.issues:
                                        issues.append({**issue, 'category': label})
                                status_val = 'BỎ QUA' if all(s == 'BỎ QUA' for s in statuses) else 'OK'
                                plan = Plan(i, name, ' | '.join(details), requests, status_val, issues)
                        elif mode=='form':
                            plan = plan_form(p, raw[i], shown[i], opt, template, text_styles=form_styles.get(i))
                        elif mode=='fill': plan=plan_fill(p,raw[i],opt)
                        elif mode=='clear': plan=plan_clear_column(p,column_grids.get(i, {}),opt)
                        elif mode=='attachment_codes':
                            plan = plan_attachment_codes(p, column_grids.get(i, {}), opt, raw.get(i, []))
                        elif mode=='folios':
                            plan = plan_folios(p, column_grids.get(i, {}), opt, raw.get(i, []))
                        elif mode=='symbols':
                            plan = plan_symbol_numbers(p, column_grids.get(i, {}), opt, raw.get(i, []))
                        elif mode=='dates':
                            plan = plan_dates(p, column_grids.get(i, {}), opt, raw.get(i, []))
                        elif mode=='scan': plan=plan_scan(p,raw[i],shown[i])
                        elif mode=='unfreeze': plan=Plan(i,name,'Bỏ cố định hàng/cột',[unfreeze(i)])
                        else: raise ValueError('Chế độ không hợp lệ')
                    except Exception as e: plan=Plan(i,name,str(e),[],'LỖI')
                    n=len(plan.requests); b=len(json.dumps(plan.requests,ensure_ascii=False).encode('utf-8'))
                    if (n>1200 or b>1800000) and not (preview and mode in ('folios', 'symbols', 'dates', 'audit')):
                        plan = Plan(i, name, 'Lô một tab quá lớn; không chia thao tác cấu trúc giữa các request',
                                    [], 'LỖI', plan.issues)
                        n=b=0
                    if plans and (count+n>1200 or size+b>1800000): commit(plans); plans=[]; count=size=0
                    plans.append(plan); count+=n; size+=b
                if plans: commit(plans)
            if mode == 'audit' and 'duplicates' in opt.get('checks', {}) and job['index'] == total:
                dup = opt['checks']['duplicates']
                groups, dup_skipped = self.find_duplicates(ids, dup['columns'], dup['first_row'])
                job['duplicate_groups'] = groups
                job['duplicate_skipped'] = dup_skipped
                if not preview and groups:
                    rows_by_tab = {}
                    for group in groups:
                        for gid, _, row, _, _ in group:
                            rows_by_tab.setdefault(gid, []).append(row)
                    self.highlight_rows(rows_by_tab, None)
                self.log(f'Trùng thừa: {len(groups)} nhóm trùng.')
                save()
            return job
        except Stopped:
            self.log('Đã dừng an toàn. Có thể tiếp tục từ checkpoint.'); return job
        finally: save()
