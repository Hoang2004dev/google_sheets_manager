import re
import unicodedata
from datetime import date, timedelta

from openpyxl.utils import get_column_letter
from excel_reports import write_audit_report, write_cell_issue_report
from sheet_ops import Plan, RED, cell_in_grid, column_cells, consecutive_rows, fmt, parse_cell, rng, row_has

EPOCH = date(1899, 12, 30)
MONTH_YEAR_RE = re.compile(r'^\d{1,2}\s*[/.-]\s*\d{2,4}$')
YEAR_ONLY_RE = re.compile(r'^\d{4}$')
DMY_RE = re.compile(r'^(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{2,4})$')
YMD_RE = re.compile(r'^(\d{4})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{1,2})$')
VN_DATE_RE = re.compile(r'^(?:ngày\s+)?(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})$', re.I)


def _cell_text(data):
    if 'formattedValue' in data:
        return str(data['formattedValue'])
    entered = data.get('userEnteredValue', {})
    value = data.get('effectiveValue', {} if 'formulaValue' in entered else entered)
    if 'numberValue' in value:
        number = value['numberValue']
        return str(int(number)) if number == int(number) else str(number)
    return str(value.get('stringValue', ''))


def _red_requests(sheet_id, column, rows):
    return [
        fmt(rng(sheet_id, block[0], block[-1] + 1, column, column + 1),
            {'backgroundColorStyle': {'rgbColor': RED}}, ['backgroundColorStyle'])
        for block in consecutive_rows(sorted(rows))
    ]


def plan_symbol_numbers(tab, grid, options, raw):
    sheet_id, name = tab['sheetId'], tab['title']
    address = options['cell']
    first_row, column = parse_cell(address)
    if not cell_in_grid(tab, first_row, column):
        return Plan(sheet_id, name, f'Ô bắt đầu {address} nằm ngoài tab', [], 'BỎ QUA')

    stop = next((r + 1 for r in reversed(range(first_row, len(raw))) if row_has(raw[r])), first_row)
    cells = dict(column_cells(grid, first_row, column))
    letter = get_column_letter(column + 1)

    issues = {}
    previous = None
    for row in range(first_row, stop):
        text = _cell_text(cells.get(row, {})).strip()
        if not text:
            issues[row] = {
                'cell': f'{letter}{row + 1}',
                'value': '',
                'reason': 'Ô số, ký hiệu trống.',
            }
            continue
        match = re.match(r'^([0-9]+)', text)
        if not match:
            continue
        number = int(match.group(1))
        if previous is not None:
            prev_row, prev_number, prev_text = previous
            if number <= prev_number:
                issues.setdefault(prev_row, {
                    'cell': f'{letter}{prev_row + 1}',
                    'value': prev_text,
                    'reason': f'Số đầu {prev_number} không nhỏ hơn số kế tiếp {number} ở {letter}{row + 1}.',
                })
                issues[row] = {
                    'cell': f'{letter}{row + 1}',
                    'value': text,
                    'reason': f'Số đầu {number} không lớn hơn số trước {prev_number} ở {letter}{prev_row + 1}.',
                }
        previous = (row, number, text)

    requests = _red_requests(sheet_id, column, issues)
    ordered_issues = [issues[row] for row in sorted(issues)]
    detail = f'Từ {address}, phát hiện {len(ordered_issues)} ô lỗi.'
    return Plan(sheet_id, name, detail, requests, issues=ordered_issues)


def parse_date_cell(data):
    """Parse a date cell into (date | None, normalized_text | None, writable, error)."""
    entered = data.get('userEnteredValue', {})
    value = data.get('effectiveValue', {} if 'formulaValue' in entered else entered)
    writable = 'stringValue' in entered or 'numberValue' in entered
    number_type = data.get('effectiveFormat', {}).get('numberFormat', {}).get('type')
    formatted = _cell_text(data).strip()

    if 'numberValue' in value and number_type in ('DATE', 'DATE_TIME'):
        if MONTH_YEAR_RE.fullmatch(formatted) or YEAR_ONLY_RE.fullmatch(formatted):
            return None, None, writable, ''
        parsed = EPOCH + timedelta(days=int(value['numberValue']))
        normalized = f'{parsed:%d/%m/%Y}'
        replacement = normalized if writable and formatted != normalized else None
        return parsed, replacement, writable, ''

    text = formatted
    if not text:
        return None, None, writable, ''
    if MONTH_YEAR_RE.fullmatch(text) or YEAR_ONLY_RE.fullmatch(text):
        return None, None, writable, ''

    year = month = day = None
    if m := DMY_RE.fullmatch(text):
        day, month, raw_year = map(int, m.groups())
        year = (1900 + raw_year if raw_year >= 50 else 2000 + raw_year) if len(m.group(3)) == 2 else raw_year
    elif m := YMD_RE.fullmatch(text):
        year, month, day = map(int, m.groups())
    elif m := VN_DATE_RE.fullmatch(text):
        day, month, year = map(int, m.groups())
    else:
        return None, None, writable, ''

    try:
        parsed = date(year, month, day)
    except ValueError:
        return None, None, writable, f'Ngày không hợp lệ: {text}.'

    normalized = f'{parsed:%d/%m/%Y}'
    replacement = normalized if writable and text != normalized else None
    return parsed, replacement, writable, ''


def plan_dates(tab, grid, options, raw):
    sheet_id, name = tab['sheetId'], tab['title']
    address = options['cell']
    first_row, column = parse_cell(address)
    if not cell_in_grid(tab, first_row, column):
        return Plan(sheet_id, name, f'Ô bắt đầu {address} nằm ngoài tab', [], 'BỎ QUA')

    stop = next((r + 1 for r in reversed(range(first_row, len(raw))) if row_has(raw[r])), first_row)
    cells = dict(column_cells(grid, first_row, column))
    letter = get_column_letter(column + 1)

    edits = {}
    issues = {}
    previous = None
    for row in range(first_row, stop):
        data = cells.get(row, {})
        parsed, replacement, _, error = parse_date_cell(data)
        if error:
            issues[row] = {'cell': f'{letter}{row + 1}', 'value': _cell_text(data).strip(), 'reason': error}
            continue
        if parsed is None:
            if not _cell_text(data).strip():
                issues[row] = {
                    'cell': f'{letter}{row + 1}',
                    'value': '',
                    'reason': 'Ô ngày tháng trống.',
                }
            continue
        if replacement is not None:
            edits[row] = replacement
        display = replacement or f'{parsed:%d/%m/%Y}'
        if previous is not None:
            prev_row, prev_date, prev_text = previous
            if parsed < prev_date:
                issues.setdefault(prev_row, {
                    'cell': f'{letter}{prev_row + 1}',
                    'value': prev_text,
                    'reason': f'Ngày {prev_text} lớn hơn ngày kế tiếp {display} ở {letter}{row + 1}.',
                })
                issues[row] = {
                    'cell': f'{letter}{row + 1}',
                    'value': display,
                    'reason': f'Ngày {display} nhỏ hơn ngày trước {prev_text} ở {letter}{prev_row + 1}.',
                }
        previous = (row, parsed, display)

    requests = []
    for block in consecutive_rows(sorted(edits)):
        requests.append({'updateCells': {
            'start': {'sheetId': sheet_id, 'rowIndex': block[0], 'columnIndex': column},
            'rows': [{'values': [{'userEnteredValue': {'stringValue': edits[row]}}]} for row in block],
            'fields': 'userEnteredValue',
        }})
    requests.extend(_red_requests(sheet_id, column, issues))
    ordered_issues = [issues[row] for row in sorted(issues)]
    detail = f'Từ {address}, chuẩn hóa {len(edits)} ô, phát hiện {len(ordered_issues)} ô lỗi.'
    return Plan(sheet_id, name, detail, requests, issues=ordered_issues)


def plan_authors(tab, grid, options, raw):
    sheet_id, name = tab['sheetId'], tab['title']
    address = options['cell']
    first_row, column = parse_cell(address)
    if not cell_in_grid(tab, first_row, column):
        return Plan(sheet_id, name, f'Ô bắt đầu {address} nằm ngoài tab', [], 'BỎ QUA')

    phrase = options['phrase'].strip()
    if not phrase:
        raise ValueError('Nhập tên xã hoặc cụm từ cần tìm.')
    expected = unicodedata.normalize('NFC', phrase).casefold()
    stop = next((r + 1 for r in reversed(range(first_row, len(raw))) if row_has(raw[r])), first_row)
    cells = dict(column_cells(grid, first_row, column))
    letter = get_column_letter(column + 1)

    issues = {}
    for row in range(first_row, stop):
        value = cells.get(row, {}).get('formattedValue', '')
        if expected not in unicodedata.normalize('NFC', value).casefold():
            reason = f'Thiếu cụm từ “{phrase}”.' if value.strip() else 'Ô tác giả trống.'
            issues[row] = {'cell': f'{letter}{row + 1}', 'value': value, 'reason': reason}

    requests = _red_requests(sheet_id, column, issues)
    ordered_issues = [issues[row] for row in sorted(issues)]
    detail = f'Từ {address}, phát hiện {len(ordered_issues)} ô lỗi.'
    return Plan(sheet_id, name, detail, requests, issues=ordered_issues)


def write_issue_report(path, job, title):
    results = job['results']
    issues = ((gid, tab['name'], issue['cell'], issue['value'], issue['reason'])
              for gid, tab in results.items() for issue in tab.get('issues', []))
    skipped = [(tab['name'], tab['detail']) for tab in results.values() if tab['status'] in ('BỎ QUA', 'LỖI')]
    write_cell_issue_report(path, job['sid'], title, issues, skipped)


def write_audit_job_report(path, job):
    results = job['results']
    cell_issues = (
        (issue.get('category', ''), gid, tab['name'], issue['cell'], issue['value'], issue['reason'])
        for gid, tab in results.items()
        for issue in tab.get('issues', [])
    )
    skipped = [(tab['name'], tab['detail']) for tab in results.values() if tab['status'] in ('BỎ QUA', 'LỖI')]
    skipped.extend(job.get('duplicate_skipped', []))
    dup_opt = job.get('options', {}).get('checks', {}).get('duplicates') or {}
    write_audit_report(
        path,
        job['sid'],
        cell_issues,
        dup_opt.get('columns'),
        job.get('duplicate_groups', ()),
        skipped,
    )
