"""Small, local project registry and safe sheet utilities."""
import json
import re
import uuid
from datetime import datetime
from pathlib import Path
from collections import defaultdict
from functools import cache
from core import natural
from platform_support import private_write
from sheet_ops import has, parse_cell, props


def save_json(path, value):
    private_write(path, json.dumps(value, ensure_ascii=False, indent=2))


def load_json(path, default):
    if not path.exists(): return default
    return json.loads(path.read_text(encoding='utf-8'))


def clean_name(name, remove='', normalize=True):
    if remove: name = name.replace(remove, '')
    if normalize:
        name = ' '.join(name.split())
        name = re.sub(r'(?<=\d)\s*[-–—−]\s*(?=\d)', '-', name)
        name = re.sub(r'(?<=\d)\s*[, .]\s*(?=\d)', lambda m: '.' if ',' in m[0] or '.' in m[0] else ' ', name)
    return name.strip()


def check_title(name):
    if not name.strip() or len(name)>100 or any(c in name for c in '[]:*?/\\') or any(ord(c)<32 for c in name):
        raise ValueError(f'Tên sheet không hợp lệ: {name!r}')
    return name


def text(v):
    if v is None: return ''
    if isinstance(v,float) and v.is_integer(): return str(int(v))
    return str(v).strip()


def code(v):
    return clean_name(text(v)).casefold()


def read_catalog(path, tab=None):
    from openpyxl import load_workbook
    wb=load_workbook(path, read_only=True, data_only=True)
    try:
        ws=wb[tab] if tab else wb.active
        iterator=ws.iter_rows(values_only=True)
        header=None
        for idx,row in enumerate(iterator,1):
            names=[re.sub(r'\s+',' ',text(v)).upper() for v in row]
            if any(re.fullmatch(r'SHS_\d+',n) for n in names):
                header=names; break
            if idx>=30: break
        if header is None: raise ValueError('Không tìm thấy SHS_01… trong 30 hàng đầu.')
        pairs={}
        for i,n in enumerate(header):
            m=re.fullmatch(r'(?:SH|H|SHS)_(\d+)',n)
            if m:
                k=f'{int(m[1]):02d}'; side='hs' if n.startswith('SHS') else 'box'
                if side in pairs.setdefault(k,{}): raise ValueError('Cột trùng: '+n)
                pairs[k][side]=i
        if '01' not in pairs or any(set(p)!={'hs','box'} for p in pairs.values()): raise ValueError('Cần đủ cặp H_01/SH_01 và SHS_01, SH_02 và SHS_02…')
        versions=sorted(pairs,key=int)
        def col(*labels): return next((i for i,n in enumerate(header) if n in labels),None)
        ti=col('TIÊU ĐỀ','TIEU DE','TIÊU ĐỀ MÃ TẠM'); mi=col('MÃ TẠM','MA TAM')
        if ti is not None and header[ti]=='TIÊU ĐỀ MÃ TẠM': mi=ti
        records=[]; boxes={}; seen=set()
        for line,row in enumerate(iterator,idx+1):
            def get(i): return text(row[i]) if i is not None and i<len(row) else ''
            aliases={}
            for ver,p in pairs.items():
                b,h=get(p['box']),get(p['hs'])
                if b: boxes[ver]=b
                if not h: continue
                b=boxes.get(ver,'')
                if not b: raise ValueError(f'Hàng {line}, đời {ver}: thiếu số hộp.')
                aliases[ver]=clean_name(f'{b}-{h}')
            if not aliases: continue
            base=aliases.get('01')
            if not base: raise ValueError(f'Hàng {line}: thiếu mã gốc 01.')
            basekey=code(base)
            if basekey in seen: raise ValueError(f'Hàng {line}: mã gốc trùng {base}.')
            seen.add(basekey)
            records.append(dict(base=base, aliases=aliases,title=get(ti),temp=get(mi),line=line))
        if not records: raise ValueError('Danh mục không có hồ sơ.')
        return dict(versions=versions,records=records)
    finally: wb.close()


class ProjectState:
    def __init__(self, root, sid):
        self.root=root/sid; self.root.mkdir(parents=True,exist_ok=True)
        self.path=self.root/'state.json'
        self.observation_pending = False
        self.data=load_json(self.path,dict(bindings={},history=[],catalog={},counts={},version='01'))
        for k,v in dict(bindings={},history=[],catalog={},counts={},version='01').items(): self.data.setdefault(k,v)
    def save(self): save_json(self.path,self.data)
    def event(self,action,detail='',gid=None,before='',after=''):
        self.data['history'].append(dict(at=datetime.now().isoformat(timespec='seconds'),action=action,detail=detail,gid=gid,before=before,after=after))
    def observe(self, tabs):
        bindings = self.data['bindings']
        previous = len(self.data['history'])
        present = set()
        for tab in tabs:
            gid = str(tab['sheetId'])
            name = tab['title']
            present.add(gid)
            if gid not in bindings:
                bindings[gid] = dict(guid=str(uuid.uuid4()), name=name, base='', present=True)
                self.event('Phát hiện sheet', gid=gid, after=name)
            else:
                binding = bindings[gid]
                if binding['name'] != name:
                    self.event('Đổi tên (đồng bộ)', gid=gid, before=binding['name'], after=name)
                if not binding.get('present', True):
                    self.event('Sheet xuất hiện lại', gid=gid, after=name)
                binding.update(name=name, present=True)
        for gid, binding in bindings.items():
            if gid not in present and binding.get('present', True):
                binding['present'] = False
                self.event('Không còn sheet', gid=gid, before=binding['name'])
        if self.observation_pending or len(self.data['history']) != previous:
            self.observation_pending = True
            self.save()
            self.observation_pending = False

    def compare(self, tabs, version):
        normalized = cache(code)
        records = self.data['catalog'].get('records', [])
        by_base = {normalized(record['base']): record for record in records}
        aliases = defaultdict(set)
        for base, record in by_base.items():
            names = list(record['aliases'].values()) if version == 'all' else [record['aliases'].get(version, '')]
            for name in (*names, record['temp']):
                if name:
                    aliases[normalized(name)].add(base)

        rows = []
        matched = defaultdict(int)
        possible = set()
        for tab in tabs:
            gid = str(tab['sheetId'])
            binding = self.data['bindings'].get(gid, {})
            base = normalized(binding.get('base', ''))
            candidates = aliases.get(normalized(tab['title']), ())
            record = by_base.get(base)
            if record:
                status = 'Đã liên kết'
            elif base:
                status = 'Mất mã gốc'
                possible.update(candidates)
            elif len(candidates) == 1:
                base = next(iter(candidates))
                record = by_base[base]
                status = 'Khớp tên (chưa khóa)'
            else:
                status = 'Mơ hồ' if candidates else 'Ngoài danh mục'
                possible.update(candidates)
            if record:
                matched[base] += 1
            rows.append(dict(gid=gid, name=tab['title'], guid=binding.get('guid', ''),
                             record=record, status=status, candidates=sorted(candidates)))

        duplicates = {base for base, count in matched.items() if count > 1}
        for row in rows:
            if row['record'] and normalized(row['record']['base']) in duplicates:
                row['status'] = 'Trùng hồ sơ'
        possible.update(duplicates)
        missing = [record for base, record in by_base.items() if base not in matched and base not in possible]
        uncertain = [record for base, record in by_base.items() if base in possible]
        return rows, missing, uncertain

    def bind(self,gid,base):
        b=self.data['bindings'][str(gid)]
        if base and not any(code(r['base'])==code(base) for r in self.data['catalog'].get('records',[])): raise ValueError('Không có mã gốc này.')
        if base and any(k!=str(gid) and x.get('present') and code(x.get('base'))==code(base) for k,x in self.data['bindings'].items()): raise ValueError('Hồ sơ đã liên kết với sheet khác.')
        self.event('Liên kết danh mục',gid=str(gid),before=b.get('base',''),after=base); b['base']=base; self.save()


def plan_renames(tabs,changes):
    current={p['sheetId']:p['title'] for p in tabs}
    if not set(changes)<=set(current): raise ValueError('Sheet đã biến mất.')
    changes={i:check_title(n) for i,n in changes.items() if n!=current[i]}
    final=[changes.get(i,n).casefold() for i,n in current.items()]
    if len(set(final))!=len(final): raise ValueError('Tên đích trùng nhau hoặc trùng sheet khác. Không đổi tên nào.')
    return [props(i,'title',title='__ESM_'+uuid.uuid4().hex) for i in changes]+[props(i,'title',title=n) for i,n in changes.items()]


def last_row(rows,exclude=None):
    return max((i+1 for i,r in enumerate(rows) if any(has(v) for j,v in enumerate(r) if j!=exclude)),default=0)


def count_rows(rows): return max(0,last_row(rows)-4)


def sequence_request(p,rows,start):
    r,c=parse_cell(start); end=last_row(rows,exclude=c)
    if c>=p['gridProperties']['columnCount']: raise ValueError(f'{p["title"]}: cột STT ngoài lưới.')
    if end<=r: return None
    return {'updateCells':{'start':{'sheetId':p['sheetId'],'rowIndex':r,'columnIndex':c},'rows':[{'values':[{'userEnteredValue':{'numberValue':i}}]} for i in range(1,end-r+1)],'fields':'userEnteredValue'}}


def range_tabs(tabs,start,end):
    ordered=sorted(tabs,key=lambda p:natural(p['title'])); names=[p['title'] for p in ordered]
    if start not in names or end not in names: raise ValueError('Tên hồ sơ đầu/cuối phải tồn tại.')
    a,b=names.index(start),names.index(end)
    if a>b: raise ValueError('Khoảng hồ sơ bị đảo.')
    return ordered[a:b+1]


def read_rows(service,sid,tabs):
    for offset in range(0,len(tabs),20):
        batch=tabs[offset:offset+20]
        response=service.sheets.spreadsheets().values().batchGetByDataFilter(spreadsheetId=sid,body={'dataFilters':[{'gridRange':{'sheetId':p['sheetId']}} for p in batch],'valueRenderOption':'FORMULA'}).execute(num_retries=3)
        found={}
        for item in response.get('valueRanges',[]):
            for f in item['dataFilters']:
                found[f['gridRange']['sheetId']]=item['valueRange'].get('values',[])
        for p in batch:
            if p['sheetId'] not in found: raise ValueError('API không trả dữ liệu cho '+p['title'])
            yield p,found[p['sheetId']]
