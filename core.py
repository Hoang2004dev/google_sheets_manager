from __future__ import annotations
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import urlparse

EXTENSIONS = {'.xlsx', '.xlsm', '.xls'}
POLICIES = ('skip', 'rename', 'backup')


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


def unique_title(base: str, used: set[str]) -> str:
    base = title(base)
    if key(base) not in used:
        return base
    n = 2
    while True:
        suffix = f' ({n})'
        candidate = base[:100-len(suffix)] + suffix
        if key(candidate) not in used:
            return candidate
        n += 1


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
    result = []
    for p in sorted((p for p in paths if p.is_file() and not p.name.startswith('~$') and p.suffix.lower() in EXTENSIONS), key=lambda p: natural(str(p.relative_to(folder)))):
        e = Entry(p)
        try:
            e.signature = signature(p)
            sheets = local_sheets(p)
            if not sheets:
                raise ValueError('Không có worksheet hiển thị.')
            if not all_tabs or len(sheets) == 1:
                e.targets = [(sheets[0], title(p.stem))]
            else:
                e.targets = [(s, title(f'{p.stem} - {s}')) for s in sheets]
            if signature(p) != e.signature:
                raise ValueError('File thay đổi trong khi quét. Hãy quét lại.')
        except Exception as exc:
            e.error = str(exc)
        result.append(e)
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
    actual = desired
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
        else:
            raise ValueError('Chính sách không hợp lệ.')
    requests.append({'updateSheetProperties': {'properties': {'sheetId': new_id, 'title': actual}, 'fields': 'title'}})
    return requests, actual, backup
