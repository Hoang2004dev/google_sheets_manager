import re
from dataclasses import dataclass

from openpyxl.utils import get_column_letter
from excel_reports import write_cell_issue_report
from sheet_ops import Plan, RED, cell_in_grid, column_cells, consecutive_rows, fmt, parse_cell, rng, row_has


@dataclass
class FolioEntry:
    text: str
    start: int | None = None
    end: int | None = None
    writable: bool = False
    error: str = ''
    repaired: bool = False


def read_folio(data, next_start=None):
    entered = data.get('userEnteredValue', {})
    value = data.get('effectiveValue', {} if 'formulaValue' in entered else entered)
    text = data.get('formattedValue', str(next(iter(value.values()), '')))
    number_type = data.get('effectiveFormat', {}).get('numberFormat', {}).get('type')
    if 'numberValue' in value and number_type in ('DATE', 'DATE_TIME', 'TIME'):
        return FolioEntry(text, error='Ô đang lưu ngày hoặc giờ, cần kiểm tra lại số tờ.')
    if 'numberValue' in value:
        number = value['numberValue']
        source = str(int(number)) if number == int(number) else str(number)
    else:
        source = value.get('stringValue', '')
    if not source.strip() and (not value or 'stringValue' in value):
        return FolioEntry(text, error='Ô số tờ trống.')
    match = re.fullmatch(r'([0-9]+)(?:\s*[-–—−‑‒]\s*([0-9]+))?', source.strip())
    if not match:
        return FolioEntry(text, error='Sai định dạng. Cần số nguyên hoặc khoảng như 2-5.')
    digits = [n.lstrip('0') or '0' for n in match.groups() if n is not None]
    if any(len(n) > 3 or int(n) > 500 for n in digits):
        return FolioEntry(text, error='Số tờ vượt quá 500.')
    if '0' in digits:
        return FolioEntry(text, error='Số tờ phải bắt đầu từ 1.')
    start = int(digits[0])
    end = int(digits[1]) if len(digits) == 2 else None
    writable = 'stringValue' in entered or 'numberValue' in entered
    if end is not None and end < start:
        if writable and next_start is not None and next_start > start:
            return FolioEntry(text, start, next_start - 1, writable, repaired=True)
        return FolioEntry(text, error=f'Số cuối {end} nhỏ hơn số đầu {start}.')
    return FolioEntry(text, start, end, writable)


def plan_folios(tab, grid, options, raw):
    sheet_id, name = tab['sheetId'], tab['title']
    address = options['cell']
    first_row, column = parse_cell(address)
    if not cell_in_grid(tab, first_row, column):
        return Plan(sheet_id, name, f'Ô bắt đầu {address} nằm ngoài tab', [], 'BỎ QUA')
    stop = next((r + 1 for r in reversed(range(first_row, len(raw))) if row_has(raw[r])), first_row)
    cells = dict(column_cells(grid, first_row, column))
    # Resolve consecutive reversed ranges from the bottom, using only the adjacent row.
    entries = []
    next_start = None
    for row in reversed(range(first_row, stop)):
        entry = read_folio(cells.get(row, {}), next_start)
        entries.append(entry)
        next_start = entry.start
    entries.reverse()
    letter = get_column_letter(column + 1)
    issues = {}
    edits = {}
    previous = None
    for index, entry in enumerate(entries):
        row = first_row + index
        start, end, reason = entry.start, entry.end, entry.error
        if not reason and previous:
            prev_row, prev_end = previous
            if start < prev_end:
                reason = f'Số đầu {start} nhỏ hơn số cuối {prev_end} ở {letter}{prev_row + 1}.'
        if not reason and end is None and index + 1 < len(entries):
            end = entries[index + 1].start
            if not entry.writable:
                reason = 'Kết quả công thức chỉ có một số. Cần bổ sung mốc kết thúc trong công thức.'
            elif end is None:
                reason = 'Thiếu mốc để xác định số tờ kết thúc.'
            elif end < start:
                reason = f'Mốc kế tiếp {end} nhỏ hơn số đầu {start}.'
        if reason:
            issues[row] = {'cell': f'{letter}{row + 1}', 'value': entry.text, 'reason': reason}
            continue
        if end is not None:
            if entry.repaired or entry.end is None:
                edits[row] = f'{start}-{end}'
            previous = row, end

    requests = []
    for block in consecutive_rows(edits):
        requests.append({'updateCells': {
            'start': {'sheetId': sheet_id, 'rowIndex': block[0], 'columnIndex': column},
            'rows': [{'values': [{'userEnteredValue': {'stringValue': edits[row]}}]} for row in block],
            'fields': 'userEnteredValue',
        }})
    for block in consecutive_rows(issues):
        requests.append(fmt(rng(sheet_id, block[0], block[-1] + 1, column, column + 1),
                            {'backgroundColorStyle': {'rgbColor': RED}}, ['backgroundColorStyle']))
    detail = f'Từ {address}, chuẩn hóa {len(edits)} ô, phát hiện {len(issues)} ô lỗi.'
    return Plan(sheet_id, name, detail, requests, issues=list(issues.values()))


def write_folio_report(path, job):
    results = job['results']
    issues = ((gid, tab['name'], issue['cell'], issue['value'], issue['reason'])
              for gid, tab in results.items() for issue in tab.get('issues', []))
    skipped = [(tab['name'], tab['detail']) for tab in results.values() if tab['status'] in ('BỎ QUA', 'LỖI')]
    write_cell_issue_report(path, job['sid'], 'Lỗi số tờ', issues, skipped)
