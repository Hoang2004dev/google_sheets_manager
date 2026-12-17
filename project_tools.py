"""Small, local project registry and safe sheet utilities."""
import json
import re
import uuid
from collections import Counter
from core import natural
from platform_support import private_write
from sheet_ops import has, parse_cell, props, record_name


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


def tab_color(tab):
    style = tab.get('tabColorStyle', {})
    rgb = style.get('rgbColor', tab.get('tabColor'))
    if rgb is None:
        return style.get('themeColor')
    return '#' + ''.join(f'{round(rgb.get(channel, 0) * 255):02X}' for channel in ('red', 'green', 'blue'))


COLOR_NAMES = {
    '#000000': 'Đen', '#FFFFFF': 'Trắng', '#FF0000': 'Đỏ', '#FF9900': 'Cam',
    '#FFFF00': 'Vàng', '#00FF00': 'Xanh lá', '#00FFFF': 'Xanh ngọc', '#0000FF': 'Xanh dương',
    '#9900FF': 'Tím', '#FF00FF': 'Hồng tím', '#808080': 'Xám',
}


def tab_color_label(color):
    if color is None:
        return 'Không màu'
    return COLOR_NAMES.get(color, color if color.startswith('#') else f'Chủ đề {color}')


def tab_statistics(tabs):
    colors = Counter()
    numbers = set()
    for tab in tabs:
        colors[tab_color(tab)] += 1
        match = re.fullmatch(r'(?:[0-9]+\s*[-–—−]\s*)?([0-9]+)', tab['title'].strip())
        if match and (number := int(match[1])) > 0:
            numbers.add(number)
    missing = []
    last = 0
    for number in sorted(numbers):
        if number > last + 1:
            missing.append((last + 1, number - 1))
        last = number
    return colors, last, missing


def tabs_in_scope(tabs, scope, selected):
    if scope == 'Tab đã chọn':
        return [tab for tab in tabs if str(tab['sheetId']) in selected]
    if scope == 'Tab hồ sơ dạng số':
        return [tab for tab in tabs if record_name(tab['title'])]
    return list(tabs)


def check_title(name):
    if not name.strip() or len(name)>100 or any(c in name for c in '[]:*?/\\') or any(ord(c)<32 for c in name):
        raise ValueError(f'Tên sheet không hợp lệ: {name!r}')
    return name


class ProjectState:
    def __init__(self, root, sid):
        self.root=root/sid; self.root.mkdir(parents=True,exist_ok=True)
        self.path=self.root/'state.json'
        self.data=load_json(self.path,{})
        self.data.setdefault('counts', {})

    def save(self): save_json(self.path,self.data)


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
