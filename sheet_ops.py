from __future__ import annotations
import re
import unicodedata
from copy import deepcopy
from dataclasses import dataclass, field
from core import natural

WIDTHS = (55, 140, 115, 470, 120, 95, 105)
FONT_SIZE = 15
HEADERS = ('STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú')
REPORT = 'CHINH_FORM_IN_BAO_CAO'
RED = {'red': 1, 'green': 0, 'blue': 0}
PURPLE = {'red': .502, 'green': 0, 'blue': .502}
YELLOW = {'red': 1, 'green': 1, 'blue': 0}


def record_name(name):
    return bool(re.match(r'^\s*\d+[a-z]?(?:\s*[-–—]\s*\d+(?:[.,_]\d+)?|[.,_]\d+)?(?=$|\s|\(|-|_|\.pdf$)', name, re.I))


def norm(value):
    s = unicodedata.normalize('NFD', str(value or '')).lower().replace('đ', 'd')
    return re.sub(r'[^a-z0-9]+', ' ', ''.join(c for c in s if not unicodedata.combining(c))).strip()


def header_match(rows):
    expected = set(map(norm, HEADERS))
    scores = [len(set(map(norm, row[:7])) & expected) for row in rows]
    best = max(scores, default=0)
    winners = [i for i, n in enumerate(scores) if n == best] if best else []
    if len(winners) != 1:
        raise ValueError('Tiêu đề mơ hồ: ' + ', '.join(str(i+1) for i in winners[:20]) if winners else 'Không tìm thấy tiêu đề A:G')
    return winners[0], best


def cell(rows, r, c):
    return rows[r][c] if 0 <= r < len(rows) and 0 <= c < len(rows[r]) else ''


def has(v):
    return v is not None and (not isinstance(v, str) or bool(v.strip()))


def row_has(row, start=0, stop=None):
    return any(has(x) for x in row[start:stop])


def parse_cell(text):
    m = re.fullmatch(r'\$?([A-Z]{1,3})\$?([1-9]\d*)', text.strip().upper())
    if not m:
        raise ValueError('Nhập ô hợp lệ, ví dụ E5')
    c = 0
    for ch in m[1]: c = c*26 + ord(ch)-64
    r = int(m[2])
    if c > 18278 or r > 10000000: raise ValueError('Ô ngoài giới hạn')
    return r-1, c-1


def folio(v):
    s = re.sub(r'[–—−‑‒]', '-', str(v).strip())
    m = re.fullmatch(r'(\d+)\s*([a-z]?)(?:\s*[-/]\s*(\d+)\s*([a-z]?))?', s, re.I)
    if not m: return None
    a, b = int(m[1]), int(m[3] or m[1]); sa, sb = m[2].lower(), (m[4] or '').lower()
    if min(a,b) < 1: return None
    return a,b,sa,m[3] is not None, a>b or (a==b and m[3] is not None and sa>sb)


def year(v):
    m = re.search(r'(?<!\d)((?:18|19|20)\d{2})(?!\d)', str(v))
    return m[1] if m else ''


def rng(i, r0,r1,c0,c1):
    return dict(sheetId=i,startRowIndex=r0,endRowIndex=r1,startColumnIndex=c0,endColumnIndex=c1)


def props(i, fields, **kw):
    return {'updateSheetProperties': {'properties':dict(sheetId=i,**kw),'fields':fields}}


def fmt(area, style, fields=None):
    return {'repeatCell':dict(range=area,cell={'userEnteredFormat':style},fields='userEnteredFormat' if fields is None else ','.join('userEnteredFormat.'+x for x in fields))}


def val(area, value):
    return {'repeatCell':dict(range=area,cell={'userEnteredValue':{'numberValue':value} if isinstance(value,int) else {'stringValue':str(value)}},fields='userEnteredValue')}


def dim(i,axis,a,b,size=None):
    area=dict(sheetId=i,dimension=axis,startIndex=a,endIndex=b)
    if size is None: return {'deleteDimension':{'range':area}}
    return {'updateDimensionProperties':dict(range=area,properties={'pixelSize':size},fields='pixelSize')}


def unfreeze(i):
    return props(i,'gridProperties.frozenRowCount,gridProperties.frozenColumnCount',gridProperties={'frozenRowCount':0,'frozenColumnCount':0})


def color_tab(i,color):
    return props(i,'tabColorStyle',tabColorStyle={'rgbColor':color})


def intersects(m,r0,r1,c0,c1):
    return m.get('startRowIndex',0)<r1 and m['endRowIndex']>r0 and m.get('startColumnIndex',0)<c1 and m['endColumnIndex']>c0


def sort_requests(tabs, descending=False, records_only=True, ids=None):
    current = sorted(tabs,key=lambda p:p['index'])
    target = list(current)
    slots = [i for i,p in enumerate(current) if (ids is None or p['sheetId'] in ids) and (not records_only or record_name(p['title']))]
    for i,p in zip(slots, sorted((current[i] for i in slots),key=lambda p:natural(p['title']),reverse=descending)):
        target[i]=p
    ids = [p['sheetId'] for p in current]
    requests=[]
    for i,p in enumerate(target):
        j=ids.index(p['sheetId'])
        if j!=i:
            requests.append(props(p['sheetId'],'index',index=i))
            ids.insert(i,ids.pop(j))
    return requests, [p['title'] for p in target]


@dataclass
class Plan:
    id: int
    name: str
    detail: str
    requests: list = field(default_factory=list)
    status: str = 'OK'


def plan_form(p, raw, shown, options, template=None):
    i,name=p['sheetId'],p['title']; g=p['gridProperties']; mr,mc=g['rowCount'],g['columnCount']
    def skip(msg): return Plan(i,name,msg,[], 'BỎ QUA')
    if mc<7: return skip('Không đủ 7 cột')
    if template and i==template['id']: return skip('Bảo vệ sheet mẫu')
    try: h,score=header_match(shown)
    except ValueError as e: return skip(str(e))
    remove=max(0,h-3); insert=max(0,3-h)
    if remove and any(row_has(r) for r in raw[:remove]): return skip('Hàng đầu cần xóa có dữ liệu; không tự xóa')
    if any(row_has(r,7) for r in raw[:remove]) and not options.get('delete_cols'): return skip('Phần đầu có dữ liệu H+; cần chỉnh tay')
    # Only remove genuinely empty tail. Never truncate at an internal blank gap.
    last=max((j+1 for j,r in enumerate(raw) if row_has(r)),default=h+1)
    last=max(h+1,last)
    cut=last if options.get('trim') and mr-last>=3 else mr
    delete_cols=options.get('delete_cols',False) and mc>7
    req=[unfreeze(i)]
    for m in p.get('merges',[]):
        r0,r1,c0,c1=(m.get(k,0) for k in ('startRowIndex','endRowIndex','startColumnIndex','endColumnIndex'))
        if (r0<cut<r1 or (delete_cols and c0<7<c1) or r0<remove<r1): return skip('Ô gộp giao ranh giới xóa; chỉnh tay')
        if intersects(m,0,h+1,0,7):
            if r1>h+1 or c1>7: return skip('Ô gộp tiêu đề vượt vùng A:G; chỉnh tay')
            req.append({'unmergeCells':{'range':rng(i,r0,r1,c0,c1)}})
    if cut<mr: req.append(dim(i,'ROWS',cut,mr))
    if remove: req.append(dim(i,'ROWS',0,remove))
    # Insertion at row 0 with inheritFromBefore=False is valid; append if grid too short.
    for _ in range(insert): req.append({'insertDimension':{'range':dict(sheetId=i,dimension='ROWS',startIndex=0,endIndex=1),'inheritFromBefore':False}})
    if delete_cols: req.append(dim(i,'COLUMNS',7,mc))
    end=4+max(0,last-h-1)
    final_cols=7 if delete_cols else mc
    top=rng(i,0,3,0,7)
    req.append({'repeatCell':{'range':top,'cell':{},'fields':'userEnteredValue'}})
    active=[j for j in range(h+1,last) if row_has(raw[j] if j<len(raw) else [],1,final_cols)]
    yr=next((y for j in active if (y:=year(cell(shown,j,2)))), '')
    for j,v in enumerate(('MỤC LỤC VĂN BẢN, TÀI LIỆU','Số, ký hiệu hồ sơ: '+name,'Năm: '+(yr or '[không rõ]'))): req.append(val(rng(i,j,j+1,0,1),v))
    req.append({'mergeCells':{'range':top,'mergeType':'MERGE_ROWS'}})
    # Template copies visual style, not number formats, notes, formulas, or values.
    if template:
        style_fields=['backgroundColorStyle','backgroundColor','borders','padding','horizontalAlignment','verticalAlignment','wrapStrategy','textFormat','textRotation']
        def style(area, source):
            return fmt(area,{k:v for k,v in source.items() if k in style_fields},style_fields)
        for r in range(3): req.append(style(rng(i,r,r+1,0,7),template['formats'][r][0]))
        for c in range(7):
            req.append(style(rng(i,3,4,c,c+1),template['formats'][3][c]))
            if end>4: req.append(style(rng(i,4,end,c,c+1),template['formats'][4][c]))
    format_end=7
    req.append(fmt(rng(i,0,end,0,format_end),{'textFormat':{'fontFamily':'Times New Roman','fontSize':15},'horizontalAlignment':'CENTER','verticalAlignment':'MIDDLE','wrapStrategy':'WRAP'},['textFormat.fontFamily','textFormat.fontSize','horizontalAlignment','verticalAlignment','wrapStrategy']))
    # Apply font to retained H+ data as well, without changing other formatting.
    used_cols=min(final_cols,max([7]+[len(r) for r in raw]))
    if used_cols>7: req.append(fmt(rng(i,0,end,7,used_cols),{'textFormat':{'fontFamily':'Times New Roman','fontSize':15}},['textFormat.fontFamily','textFormat.fontSize']))
    if not template:
        req.append(fmt(rng(i,0,4,0,7),{'textFormat':{'bold':True}},['textFormat.bold']))
        if end>4: req.append(fmt(rng(i,4,end,0,7),{'textFormat':{'bold':False}},['textFormat.bold']))
        border={'style':'SOLID','color':{'red':0,'green':0,'blue':0}}; none={'style':'NONE'}
        for area,b in [(top,none),(rng(i,3,end,0,7),border)]: req.append({'updateBorders':{'range':area,**{k:b for k in ('top','bottom','left','right','innerHorizontal','innerVertical')}}})
        req.append(fmt(rng(i,0,end,0,7),{},['backgroundColor','backgroundColorStyle']))
    for c,w in enumerate(options.get('widths',WIDTHS)): req.append(dim(i,'COLUMNS',c,c+1,w))
    req.append(dim(i,'ROWS',0,3,28))
    # Recalculate STT and folio only in data rows, never replace formulas or pre-existing ranges.
    stt=changed=filled=reverse=0; nxt=None
    for j in reversed(active):
        dest=4+j-h-1; text=str(cell(shown,j,5)).strip(); f=folio(text)
        if f:
            a,b,suffix,is_range,rev=f
            if rev:
                reverse+=1; req.append(fmt(rng(i,dest,dest+1,5,6),{'backgroundColorStyle':{'rgbColor':YELLOW}},['backgroundColorStyle']))
            elif not is_range and not suffix and not str(cell(raw,j,5)).startswith('='):
                out=f'{a:02d}'
                if nxt and not nxt[4] and not nxt[2] and nxt[0]-1>a: out+=f'-{nxt[0]-1:02d}'
                if out!=text: req.append(val(rng(i,dest,dest+1,5,6),out)); filled+=1
        if text: nxt=f
    for j in active:
        stt+=1; dest=4+j-h-1
        if not str(cell(raw,j,0)).startswith('=') and str(cell(shown,j,0)).strip()!=str(stt): req.append(val(rng(i,dest,dest+1,0,1),stt)); changed+=1
    if reverse: req.append(color_tab(i,RED))
    req.append({'autoResizeDimensions':{'dimensions':dict(sheetId=i,dimension='ROWS',startIndex=3,endIndex=end)}})
    return Plan(i,name,f'Tiêu đề hàng {h+1} ({score}/7); STT {changed}; F tính {filled}; F đảo {reverse}; năm {yr or "?"}; xóa đầu {remove}, đuôi {mr-cut}, cột {mc-7 if delete_cols else 0}',req)


def plan_fill(p, raw, options):
    i,name=p['sheetId'],p['title']; r,c=parse_cell(options['cell']); last=max((j+1 for j,row in enumerate(raw) if row_has(row)),default=0)
    if c>=p['gridProperties']['columnCount'] or r>=last: return Plan(i,name,'Vùng đích không tồn tại / không có dữ liệu',[], 'BỎ QUA')
    if any(intersects(m,r,last,c,c+1) for m in p.get('merges',[])): return Plan(i,name,'Vùng đích giao ô gộp',[], 'BỎ QUA')
    return Plan(i,name,f'{options["cell"]}: {last-r} ô', [val(rng(i,r,last,c,c+1),options['text'])])


def plan_scan(p, raw, shown):
    i,name=p['sheetId'],p['title']; last=max((j+1 for j,row in enumerate(raw) if row_has(row)),default=0)
    req=[]; opened={}; blanks=unknown=marked=0
    def flush(a,b,r0,r1): req.append(fmt(rng(i,r0,r1,a,b),{'backgroundColorStyle':{'rgbColor':RED}},['backgroundColorStyle']))
    for r in range(last):
        row=shown[r] if r<len(shown) else []; bad=set()
        if r>=4 and p['gridProperties']['columnCount']>=6 and not str(cell(shown,r,5)).strip(): bad.add(5); blanks+=1
        for c,x in enumerate(row):
            text = ' '.join(unicodedata.normalize('NFC',str(x)).casefold().split())
            if re.search(r'(?<!\w)không (?:rõ|có)(?!\w)', text): bad.add(c); unknown+=1
        marked+=len(bad); segments=[]
        for c in sorted(bad):
            if segments and segments[-1][1]==c: segments[-1]=(segments[-1][0],c+1)
            else: segments.append((c,c+1))
        new={s:opened.get(s,r) for s in segments}
        for (a,b),start in opened.items():
            if (a,b) not in new: flush(a,b,start,r)
        opened=new
    for (a,b),start in opened.items(): flush(a,b,start,last)
    if marked: req.append(color_tab(i,RED))
    return Plan(i,name,f'F trống {blanks}; không rõ / không có {unknown}; ô đỏ {marked}',req)
