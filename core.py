from __future__ import annotations
import json
import re
import subprocess
import sys
from collections import Counter
from dataclasses import dataclass, field
from itertools import groupby
from pathlib import Path
from urllib.parse import urlparse

EXTENSIONS = {'.xlsx', '.xlsm', '.xls'}
POLICIES = ('skip', 'rename', 'backup', 'new', 'replace', 'content')


def spreadsheet_id(value: str) -> str:
    value = value.strip()
    if re.fullmatch(r'[A-Za-z0-9_-]{15,}', value):
        return value
    u = urlparse(value)
    if u.scheme != 'https' or u.hostname != 'docs.google.com':
        raise ValueError('Hãy nhập link Google Sheets hợp lệ (docs.google.com).')
    m = re.search(r'/spreadsheets/(?:u/\d+/)?d/([A-Za-z0-9_-]+)(?:/|$)', u.path)
    if not m:
        raise ValueError('Không tìm thấy ID trang tính trong link.')
    return m.group(1)


def key(s: str) -> str:
    return s.strip().casefold()


def title(s: str) -> str:
    s = re.sub(r'[\x00-\x1f\[\]:*?/\\]', '_', s).strip().strip("'").strip()
    return s[:100] or 'Sheet'


def natural(s: str):
    return tuple((0, int(x)) if x.isdigit() else (1, x.casefold()) for x in re.split(r'(\d+)', s))


def unique_title(base: str, used: set[str], suffix='') -> str:
    base = title(base)
    candidate = base[:100 - len(suffix)] + suffix
    n = 2
    while key(candidate) in used:
        ending = suffix + f' ({n})'
        candidate = base[:100 - len(ending)] + ending
        n += 1
    return candidate


def local_sheets(path: Path) -> list[str]:
    if path.suffix.lower() == '.xls':
        import xlrd
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            return [book.sheet_names()[i] for i in range(book.nsheets)
                    if book.sheet_by_index(i).visibility == 0]
        finally:
            book.release_resources()
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        return [s.title for s in book.worksheets if s.sheet_state == 'visible']
    finally:
        book.close()


def native_sheet_names(paths: list[Path]) -> dict[Path, list[str]]:
    if not paths:
        return {}
    name = 'excel-scan.exe' if sys.platform == 'win32' else 'excel-scan'
    if getattr(sys, 'frozen', False):
        binary = Path(sys._MEIPASS) / name
    else:
        binary = Path(__file__).resolve().parent / 'native' / 'target' / 'release' / name
    try:
        if not binary.is_file():
            return {}
        response = subprocess.run(
            [str(binary)], input=json.dumps([str(path) for path in paths]).encode('utf-8'),
            capture_output=True, check=True, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
        )
        names = json.loads(response.stdout)
    except (OSError, subprocess.SubprocessError, ValueError):
        return {}
    if not isinstance(names, list) or len(names) != len(paths):
        return {}
    return {path: titles for path, titles in zip(paths, names)
            if isinstance(titles, list) and all(isinstance(title, str) for title in titles)}


@dataclass
class Entry:
    path: Path
    targets: list[tuple[str, str]] = field(default_factory=list)
    status: str = ''
    detail: str = ''
    error: str = ''
    signature: tuple[int, int] | None = None


def signature(path: Path) -> tuple[int, int]:
    st = path.stat()
    return st.st_size, st.st_mtime_ns


def scan(folder: Path, recursive: bool, all_tabs: bool) -> list[Entry]:
    if not folder.is_dir():
        raise ValueError('Thư mục không tồn tại.')
    paths = folder.rglob('*') if recursive else folder.iterdir()
    files = (p for p in paths if p.is_file() and not p.name.startswith(('~$', '.~lock.'))
             and p.suffix.lower() in EXTENSIONS)
    result = [Entry(p) for p in sorted(files, key=lambda p: natural(str(p.relative_to(folder))))]
    for entry in result:
        try:
            entry.signature = signature(entry.path)
        except OSError as exc:
            entry.error = str(exc)
    native_names = native_sheet_names([entry.path for entry in result if not entry.error])
    for e in result:
        if e.error:
            continue
        p = e.path
        try:
            sheets = native_names.get(p) or local_sheets(p)
            if signature(p) != e.signature:
                raise ValueError('File thay đổi trong khi quét. Hãy quét lại.')
            if not sheets:
                raise ValueError('Không có worksheet hiển thị.')
            if not all_tabs or len(sheets) == 1:
                e.targets = [(sheets[0], title(p.stem))]
            else:
                e.targets = [(s, title(f'{p.stem} - {s}')) for s in sheets]
        except Exception as exc:
            e.error = str(exc)
    return result


def classify(entries: list[Entry], remote: dict[str, dict], online: bool) -> None:
    counts = Counter(key(t) for e in entries if not e.error for _, t in e.targets)
    for e in entries:
        if e.error:
            e.status, e.detail = 'Lỗi file', e.error
        elif any(counts[key(t)] > 1 for _, t in e.targets):
            e.status, e.detail = 'Trùng nội bộ', 'Nhiều file/tab cùng tên đích; đổi tên file rồi quét lại.'
        elif not online:
            e.status, e.detail = 'Chưa đối chiếu', 'Cần kết nối Google Sheets.'
        else:
            matches = [remote[key(t)]['title'] for _, t in e.targets if key(t) in remote]
            n = len(matches)
            e.status = 'Đã có' if n == len(e.targets) else 'Có một phần' if n else 'Chưa có'
            e.detail = f'{n}/{len(e.targets)} tab đã có' + (': ' + ', '.join(matches) if matches else '')


def rename_requests(new_id: int, desired: str, existing: dict | None, used: set[str], policy: str, stamp: str):
    requests = []
    actual = unique_title(desired, used, suffix=' (mới)') if policy == 'new' else desired
    backup = None
    if existing:
        if policy == 'skip':
            raise ValueError('Tab đã có; không được ghi đè.')
        if policy == 'rename':
            actual = unique_title(desired, used)
        elif policy == 'backup':
            suffix = f' [bak {stamp}]'
            backup = unique_title(existing['title'][:100-len(suffix)] + suffix, used)
            requests.append({'updateSheetProperties': {'properties': {'sheetId': existing['sheetId'], 'title': backup}, 'fields': 'title'}})
        elif policy == 'replace':
            requests.append({'deleteSheet': {'sheetId': existing['sheetId']}})
            requests.append({'updateSheetProperties': {
                'properties': {'sheetId': new_id, 'index': existing.get('index', 0)}, 'fields': 'index'}})
        elif policy != 'new':
            raise ValueError('Chính sách không hợp lệ.')
    requests.append({'updateSheetProperties': {'properties': {'sheetId': new_id, 'title': actual}, 'fields': 'title'}})
    return requests, actual, backup


def content_requests(source, target, column_widths=()):
    """Replace cells in a grid while retaining the destination sheet ID."""
    if any(p.get('sheetType', 'GRID') != 'GRID' for p in (source, target)):
        raise ValueError('Chỉ thay thế nội dung sheet dạng lưới.')
    src, dst = source['gridProperties'], target['gridProperties']
    rows, cols = src['rowCount'], src['columnCount']
    target_id = target['sheetId']
    full = {'sheetId': target_id}
    source_range = dict(sheetId=source['sheetId'], startRowIndex=0, endRowIndex=rows,
                        startColumnIndex=0, endColumnIndex=cols)
    destination = dict(source_range, sheetId=target_id)
    requests = [
        {'updateSheetProperties': {'properties': {'sheetId': target_id, 'gridProperties': {
            'rowCount': max(rows, dst['rowCount']), 'columnCount': max(cols, dst['columnCount'])}},
            'fields': 'gridProperties.rowCount,gridProperties.columnCount'}},
        {'unmergeCells': {'range': full}},
        {'updateCells': {'range': full,
            'fields': 'userEnteredValue,userEnteredFormat,note,dataValidation,textFormatRuns'}},
        {'updateSheetProperties': {'properties': {'sheetId': target_id, 'gridProperties': {
            'frozenRowCount': src.get('frozenRowCount', 0),
            'frozenColumnCount': src.get('frozenColumnCount', 0)}},
            'fields': 'gridProperties.frozenRowCount,gridProperties.frozenColumnCount'}},
        {'copyPaste': {'source': source_range, 'destination': destination, 'pasteType': 'PASTE_NORMAL'}},
        {'copyPaste': {'source': source_range, 'destination': destination, 'pasteType': 'PASTE_DATA_VALIDATION'}},
    ]
    start = 0
    for width, columns in groupby(column_widths):
        end = start + sum(1 for _ in columns)
        if width is not None:
            requests.append({'updateDimensionProperties': {
                'range': {'sheetId': target_id, 'dimension': 'COLUMNS', 'startIndex': start, 'endIndex': end},
                'properties': {'pixelSize': width}, 'fields': 'pixelSize'}})
        start = end
    requests.append({'deleteSheet': {'sheetId': source['sheetId']}})
    return requests
