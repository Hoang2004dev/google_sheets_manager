from __future__ import annotations
import json
import time
from pathlib import Path
from datetime import datetime
from platform_support import private_write
from sheet_ops import (Plan, REPORT, header_match, parse_cell, plan_clear_column, plan_fill, plan_form,
                       plan_scan, row_has, sort_requests, unfreeze)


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

    def column_data(self, tabs, address, keep_khuyet):
        if not tabs:
            return {}
        address = address.strip().upper().replace('$', '')
        column = address.rstrip('0123456789')
        ranges = [f'{self.quote(p)}!{address}:{column}' for p in tabs]
        fields = 'userEnteredValue,effectiveValue' if keep_khuyet else 'userEnteredValue'
        response = self.read(self.api.get(
            spreadsheetId=self.sid, ranges=ranges,
            fields=f'sheets(properties(sheetId),data(startRow,startColumn,rowData(values({fields}))))',
        ))
        grids = {s['properties']['sheetId']: (s.get('data') or [{}])[0] for s in response.get('sheets', [])}
        if grids.keys() != {p['sheetId'] for p in tabs}:
            raise RuntimeError('API trả sai danh sách tab khi đọc cột cần xóa')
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
            self.log(f'{state or p.status} | {p.name} | {p.detail}')
        if job.get('pending'): raise RuntimeError('Lượt trước chưa xác nhận ghi. Kiểm tra Google Sheets trước khi tạo lượt mới; không tự chạy lại.')
        if not preview: save()
        mode=job['mode']; opt=job['options']; ids=job['ids']; total=len(ids)
        try:
            meta=self.meta()
            clear_start = parse_cell(opt['cell']) if mode == 'clear' else None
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
                if clear_start is not None:
                    row, column = clear_start
                    targets = [p for p in tabs if row < p['gridProperties']['rowCount']
                               and column < p['gridProperties']['columnCount']]
                    clear_data = self.column_data(targets, opt['cell'], opt.get('keep_khuyet', False))
                plans=[]; count=0; size=0
                for i in chunk:
                    p=meta.get(i); name=p['title'] if p else str(i)
                    try:
                        if p not in tabs: plan=Plan(i,name,'Tab mất/không phải lưới/báo cáo',[],'BỎ QUA')
                        elif mode=='form':
                            plan = plan_form(p, raw[i], shown[i], opt, template, text_styles=form_styles.get(i))
                        elif mode=='fill': plan=plan_fill(p,raw[i],opt)
                        elif mode=='clear': plan=plan_clear_column(p,clear_data.get(i, {}),opt)
                        elif mode=='scan': plan=plan_scan(p,raw[i],shown[i])
                        elif mode=='unfreeze': plan=Plan(i,name,'Bỏ cố định hàng/cột',[unfreeze(i)])
                        else: raise ValueError('Chế độ không hợp lệ')
                    except Exception as e: plan=Plan(i,name,str(e),[],'LỖI')
                    n=len(plan.requests); b=len(json.dumps(plan.requests,ensure_ascii=False).encode('utf-8'))
                    if n>1200 or b>1800000: plan=Plan(i,name,'Lô một tab quá lớn; không chia thao tác cấu trúc giữa các request',[],'LỖI'); n=b=0
                    if plans and (count+n>1200 or size+b>1800000): commit(plans); plans=[]; count=size=0
                    plans.append(plan); count+=n; size+=b
                if plans: commit(plans)
            return job
        except Stopped:
            self.log('Đã dừng an toàn. Có thể tiếp tục từ checkpoint.'); return job
        finally: save()
