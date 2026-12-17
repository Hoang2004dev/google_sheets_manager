from __future__ import annotations
import re
import unicodedata
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import date
from core import natural

WIDTHS = (55, 140, 115, 470, 120, 95, 105)
DEFAULT_FORM_DELETE_FROM = 'K'
DEFAULT_FORM_HIDE_FROM = 'H'
FONT_SIZE = 15
HEADERS = ('STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú')
REPORT = 'CHINH_FORM_IN_BAO_CAO'
BLACK = {'red': 0, 'green': 0, 'blue': 0}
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


def column_index(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - ord('A') + 1
    return number - 1


def parse_cell(text):
    m = re.fullmatch(r'\$?([A-Z]{1,3})\$?([1-9]\d*)', text.strip().upper())
    if not m:
        raise ValueError('Nhập ô hợp lệ, ví dụ E5')
    r = int(m[2])
    if r > 10000000: raise ValueError('Ô ngoài giới hạn')
    return r-1, column_index(m[1])


def form_columns(options):
    # Checkpoints created before the column settings stored only the delete checkbox.
    if 'delete_cols' in options:
        default_delete, default_hide = ('H' if options['delete_cols'] else ''), ''
    else:
        default_delete, default_hide = DEFAULT_FORM_DELETE_FROM, DEFAULT_FORM_HIDE_FROM
    delete_from = options.get('delete_from', default_delete)
    hide_from = options.get('hide_from', default_hide)
    columns = []
    for label, value in (('Xóa cột', delete_from), ('Ẩn cột', hide_from)):
        column = value.strip().upper()
        if column and (not re.fullmatch(r'[A-Z]{1,3}', column) or column_index(column) < len(WIDTHS)):
            raise ValueError(f'{label} cần mốc từ H đến ZZZ hoặc để trống.')
        columns.append(column)
    return tuple(columns)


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


def consecutive_rows(rows):
    block = []
    for row in rows:
        if block and row != block[-1] + 1:
            yield block
            block = []
        block.append(row)
    if block:
        yield block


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
    issues: list = field(default_factory=list)


def black_text_override(text_format):
    style = text_format.get('foregroundColorStyle')
    rgb = style.get('rgbColor') if style is not None else text_format.get('foregroundColor')
    if rgb is not None and all(rgb.get(channel, 0) == 0 for channel in BLACK) and rgb.get('alpha', 1) == 1:
        return text_format
    if style is None and rgb is None and 'link' not in text_format:
        return text_format
    updated = {**text_format, 'foregroundColorStyle': {'rgbColor': BLACK}}
    updated.pop('foregroundColor', None)
    return updated


def black_text_overrides(sheet_id, styles):
    requests = []
    for index, rule in enumerate(styles.get('conditionalFormats', [])):
        current = rule.get('booleanRule', {}).get('format', {}).get('textFormat', {})
        updated = black_text_override(current)
        if updated != current:
            replacement = deepcopy(rule)
            replacement['booleanRule']['format']['textFormat'] = updated
            requests.append({'updateConditionalFormatRule': {'index': index, 'rule': replacement}})

    for grid in styles.get('data', []):
        column_start = grid.get('startColumn', 0)
        columns = {}
        for row, row_data in enumerate(grid.get('rowData', []), grid.get('startRow', 0)):
            for column, value in enumerate(row_data.get('values', []), column_start):
                runs = value.get('textFormatRuns', [])
                if not runs:
                    continue
                updated = [{**run, 'format': black_text_override(run['format'])} if 'format' in run else run
                           for run in runs]
                if updated == runs:
                    continue
                groups = columns.setdefault(column, [])
                if not groups or groups[-1][0] + len(groups[-1][1]) != row:
                    groups.append((row, []))
                groups[-1][1].append({'values': [{'textFormatRuns': updated}]})
        for column, groups in columns.items():
            for row, rows in groups:
                requests.append({'updateCells': {
                    'start': {'sheetId': sheet_id, 'rowIndex': row, 'columnIndex': column},
                    'rows': rows, 'fields': 'textFormatRuns',
                }})
    return requests


def plan_form(p, raw, shown, options, template=None, text_styles=None):
    i,name=p['sheetId'],p['title']; g=p['gridProperties']; mr,mc=g['rowCount'],g['columnCount']
    def skip(msg): return Plan(i,name,msg,[], 'BỎ QUA')
    if mc<7: return skip('Không đủ 7 cột')
    if template and i==template['id']: return skip('Bảo vệ sheet mẫu')
    try: h,score=header_match(shown)
    except ValueError as e: return skip(str(e))
    remove=max(0,h-3); insert=max(0,3-h)
    if remove and any(row_has(r) for r in raw[:remove]): return skip('Hàng đầu cần xóa có dữ liệu; không tự xóa')
    # Only remove genuinely empty tail. Never truncate at an internal blank gap.
    last=max((j+1 for j,r in enumerate(raw) if row_has(r)),default=h+1)
    last=max(h+1,last)
    cut=last if options.get('trim') and mr-last>=3 else mr
    delete_from, hide_from = form_columns(options)
    final_cols = min(mc, column_index(delete_from)) if delete_from else mc
    hide_start = min(final_cols, column_index(hide_from)) if hide_from else final_cols
    req=[unfreeze(i)]
    for m in p.get('merges',[]):
        r0,r1,c0,c1=(m.get(k,0) for k in ('startRowIndex','endRowIndex','startColumnIndex','endColumnIndex'))
        touches_title = intersects(m, remove, h, 0, 7)
        touches_labels = intersects(m, h, h+1, 0, 7)
        if touches_title or (touches_labels and r1 == h+1):
            # Unmerge the full range before deleting columns or moving rows.
            req.append({'unmergeCells': {'range': rng(i,r0,r1,c0,c1)}})
            continue
        if r0<cut<r1 or (final_cols<mc and c0<final_cols<c1) or r0<remove<r1:
            return skip('Ô gộp giao ranh giới xóa; chỉnh tay')
        if touches_labels:
            return skip('Ô gộp hàng nhãn kéo xuống vùng dữ liệu; chỉnh tay')
    if not template and text_styles:
        # Update text runs and rule ranges while their original coordinates are still valid.
        req.extend(black_text_overrides(i, text_styles))
    if cut<mr: req.append(dim(i,'ROWS',cut,mr))
    if remove: req.append(dim(i,'ROWS',0,remove))
    # Insertion at row 0 with inheritFromBefore=False is valid; append if grid too short.
    for _ in range(insert): req.append({'insertDimension':{'range':dict(sheetId=i,dimension='ROWS',startIndex=0,endIndex=1),'inheritFromBefore':False}})
    if final_cols < mc:
        req.append(dim(i, 'COLUMNS', final_cols, mc))
    if hide_start < final_cols:
        req.append({'updateDimensionProperties': {
            'range': dict(sheetId=i, dimension='COLUMNS', startIndex=hide_start, endIndex=final_cols),
            'properties': {'hiddenByUser': True}, 'fields': 'hiddenByUser',
        }})
    end=4+max(0,last-h-1)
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
    text_format = {'fontFamily': 'Times New Roman', 'fontSize': FONT_SIZE}
    font_fields = ['textFormat.fontFamily', 'textFormat.fontSize']
    req.append(fmt(rng(i,0,end,0,7), {
        'textFormat': text_format,
        'horizontalAlignment': 'CENTER', 'verticalAlignment': 'MIDDLE', 'wrapStrategy': 'WRAP',
    }, [*font_fields, 'horizontalAlignment', 'verticalAlignment', 'wrapStrategy']))
    used_cols=min(final_cols,max([7]+[len(r) for r in raw]))
    if used_cols > 7:
        req.append(fmt(rng(i,0,end,7,used_cols), {'textFormat': text_format}, font_fields))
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
    if not template:
        black = {'foregroundColor': BLACK, 'foregroundColorStyle': {'rgbColor': BLACK}}
        req.append(fmt({'sheetId': i}, {'textFormat': black},
                       ['textFormat.foregroundColor', 'textFormat.foregroundColorStyle']))
    req.append({'autoResizeDimensions':{'dimensions':dict(sheetId=i,dimension='ROWS',startIndex=3,endIndex=end)}})
    deleted = f'{mc - final_cols} cột từ {delete_from}' if final_cols < mc else '0 cột'
    hidden = f'{final_cols - hide_start} cột từ {hide_from}' if hide_start < final_cols else '0 cột'
    return Plan(i,name,f'Tiêu đề hàng {h+1} ({score}/7); STT {changed}; F tính {filled}; F đảo {reverse}; năm {yr or "?"}; xóa đầu {remove}, đuôi {mr-cut}; xóa {deleted}; ẩn {hidden}',req)


def plan_fill(p, raw, options):
    i,name=p['sheetId'],p['title']; r,c=parse_cell(options['cell']); last=max((j+1 for j,row in enumerate(raw) if row_has(row)),default=0)
    if c>=p['gridProperties']['columnCount'] or r>=last: return Plan(i,name,'Vùng đích không tồn tại / không có dữ liệu',[], 'BỎ QUA')
    if any(intersects(m,r,last,c,c+1) for m in p.get('merges',[])): return Plan(i,name,'Vùng đích giao ô gộp',[], 'BỎ QUA')
    return Plan(i,name,f'{options["cell"]}: {last-r} ô', [val(rng(i,r,last,c,c+1),options['text'])])


def cell_in_grid(p, row, column):
    return row < p['gridProperties']['rowCount'] and column < p['gridProperties']['columnCount']


def column_cells(grid, first_row, column):
    rows = grid.get('rowData', [])
    if rows and (grid.get('startRow', 0), grid.get('startColumn', 0)) != (first_row, column):
        raise ValueError('API trả sai vùng cột cần đọc')
    for row, data in enumerate(rows, start=first_row):
        cells = data.get('values', [])
        if cells:
            yield row, cells[0]


def plan_clear_column(p, grid, options):
    sheet_id, name = p['sheetId'], p['title']
    address = options['cell']
    first_row, column = parse_cell(address)
    if not cell_in_grid(p, first_row, column):
        return Plan(sheet_id, name, f'Ô bắt đầu {address} nằm ngoài tab', [], 'BỎ QUA')

    keep_khuyet = options.get('keep_khuyet', False)
    ranges = []
    cleared = kept = 0
    for row, data in column_cells(grid, first_row, column):
        entered = data.get('userEnteredValue')
        if not entered:
            continue
        if keep_khuyet:
            text = data.get('effectiveValue', entered).get('stringValue', '')
            if re.match(r'khuyết\b', unicodedata.normalize('NFC', text.lstrip()).casefold()):
                kept += 1
                continue
        cleared += 1
        if ranges and ranges[-1][1] == row:
            ranges[-1][1] = row + 1
        else:
            ranges.append([row, row + 1])

    requests = [
        {'updateCells': {'range': rng(sheet_id, start, end, column, column + 1), 'fields': 'userEnteredValue'}}
        for start, end in ranges
    ]
    detail = f'Từ {address} trở xuống, xóa {cleared} ô'
    if keep_khuyet:
        detail += f', giữ {kept} ô bắt đầu bằng “khuyết”'
    return Plan(sheet_id, name, detail, requests)


def attachment_code_update(data):
    """Return replacement text only for cells that need a repair."""
    entered = data.get('userEnteredValue', {})
    if 'numberValue' in entered:
        number = entered['numberValue']
        kind = data.get('effectiveFormat', {}).get('numberFormat', {}).get('type', 'NUMBER')
        if kind in ('DATE', 'DATE_TIME'):
            # Preserve the displayed day/month order, including for two-digit years.
            match = re.fullmatch(r'0?([1-9])\s*([,/.-])\s*0?([1-9])\s*\2\s*(?:20)?0([0-9])',
                                 data.get('formattedValue', '').strip())
            if match:
                first, second, last = map(int, match.group(1, 3, 4))
                epoch = date(1899, 12, 30)
                if any((date(2000 + last, month, day) - epoch).days == number
                       for month, day in ((first, second), (second, first))):
                    return f'{first}, {second}, {last}'
            return None
        if kind != 'NUMBER' or number != int(number) or number < 10:
            return None
        text = str(int(number))
    elif 'stringValue' in entered:
        text = entered['stringValue']
    else:
        return None

    parts = [part.strip() for part in unicodedata.normalize('NFC', text).split(',')]
    if (len(parts) == 3 and all(re.fullmatch(r'0?[1-9]', part) for part in parts[:2])
            and re.fullmatch(r'(?:19|20)[0-9]{2}', parts[2])):
        if not parts[2].startswith('200'):
            return None
        return f'{int(parts[0])}, {int(parts[1])}, {parts[2][-1]}'

    codes = []
    for part in parts:
        # A lone lowercase suffix belongs to its digit(s). Whole words belong to the label.
        for token in re.findall(r'[0-9]+(?:[a-z](?![^\W\d_]))?|[^0-9]+', part):
            token = token.strip()
            if not token:
                continue
            if not token[0].isdigit() and not all(word.isalpha() for word in token.split()):
                return None
            codes.append(token)
    if not codes or (codes == parts and not re.search(r',\S', text)):
        return None
    return ', '.join(codes)


def blank_column_ranges(grid, first_row, column, end_row):
    start = first_row
    for row, data in column_cells(grid, first_row, column):
        if row >= end_row:
            break
        value = data.get('userEnteredValue') or data.get('effectiveValue', {})
        if any(has(v) for v in value.values()):
            if start < row:
                yield start, row
            start = row + 1
    if start < end_row:
        yield start, end_row


def plan_attachment_codes(p, grid, options, raw=()):
    sheet_id, name = p['sheetId'], p['title']
    address = options['cell']
    first_row, column = parse_cell(address)
    if not cell_in_grid(p, first_row, column):
        return Plan(sheet_id, name, f'Ô bắt đầu {address} nằm ngoài tab', [], 'BỎ QUA')

    requests = []
    changed = 0
    previous = None
    for row, data in column_cells(grid, first_row, column):
        replacement = attachment_code_update(data)
        if replacement is None:
            continue
        if previous != row - 1:
            rows = []
            requests.append({'updateCells': {
                'start': {'sheetId': sheet_id, 'rowIndex': row, 'columnIndex': column},
                'rows': rows, 'fields': 'userEnteredValue',
            }})
        rows.append({'values': [{'userEnteredValue': {'stringValue': replacement}}]})
        changed += 1
        previous = row
    detail = f'Từ {address} trở xuống, chuẩn hóa {changed} ô'
    if options.get('highlight_blanks'):
        # The last record may have data only in another column.
        end_row = next((r + 1 for r in reversed(range(first_row, len(raw))) if row_has(raw[r])), first_row)
        blanks = 0
        for start, end in blank_column_ranges(grid, first_row, column, end_row):
            requests.append(fmt(rng(sheet_id, start, end, column, column + 1),
                                {'backgroundColorStyle': {'rgbColor': RED}}, ['backgroundColorStyle']))
            blanks += end - start
        detail += f', tô đỏ {blanks} ô trống'
    return Plan(sheet_id, name, detail, requests)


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
