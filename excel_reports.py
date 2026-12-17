from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def save_report(workbook, path, skipped):
    if skipped:
        summary = workbook.create_sheet('Tab chưa kiểm tra')
        summary.append(['Tên tab', 'Lý do'])
        for row, (name, detail) in enumerate(skipped, start=2):
            summary.append([ILLEGAL_CHARACTERS_RE.sub('', name), ILLEGAL_CHARACTERS_RE.sub('', detail)])
            summary.cell(row, 1).data_type = 's'
            summary.cell(row, 2).data_type = 's'
        summary.column_dimensions['A'].width = 28
        summary.column_dimensions['B'].width = 80
    for page in workbook:
        page.freeze_panes = 'A2'
        page.auto_filter.ref = page.dimensions
        for cell in page[1]:
            cell.font = Font(bold=True)

    path = Path(path)
    with NamedTemporaryFile(dir=path.parent, suffix='.xlsx', delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        workbook.save(temp_path)
        temp_path.replace(path)
    finally:
        temp_path.unlink(missing_ok=True)
        workbook.close()


def write_linked_report(path, sid, title, headers, widths, entries, skipped):
    workbook = Workbook()
    workbook.remove(workbook.active)
    _append_linked_rows(workbook, sid, title, headers, widths, entries)
    save_report(workbook, path, skipped)


def write_duplicate_report(path, sid, columns, groups, skipped):
    entries = (((number, name, row, first, second), gid, f'{columns[0]}{row}')
               for number, group in enumerate(groups, start=1) for gid, name, row, first, second in group)
    write_linked_report(path, sid, 'Trùng thừa',
                        ['Nhóm trùng', 'Tên tab', 'Hàng', f'Cột {columns[0]}', f'Cột {columns[1]}', 'Liên kết'],
                        (14, 28, 10, 32, 70, 20), entries, skipped)


def write_cell_issue_report(path, sid, title, issues, skipped):
    entries = (((name, address, value, reason), gid, address) for gid, name, address, value, reason in issues)
    write_linked_report(path, sid, title, ['Tên tab', 'Ô', 'Giá trị', 'Lý do lỗi', 'Liên kết Google Sheets'],
                        (28, 12, 28, 80, 24), entries, skipped)


def _append_linked_rows(workbook, sid, title, headers, widths, entries):
    def new_page():
        page_title = title if title not in workbook.sheetnames else f'{title} {len(workbook.worksheets) + 1}'
        sheet = workbook.create_sheet(page_title)
        sheet.append(headers)
        for col, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(col)].width = width
        return sheet

    sheet = new_page()
    row = 1
    for values, gid, address in entries:
        if row == 65001:
            sheet = new_page()
            row = 1
        row += 1
        sheet.append([ILLEGAL_CHARACTERS_RE.sub('', v) if isinstance(v, str) else v for v in values]
                     + [f'Mở ô {address}'])
        for col, value in enumerate(values, start=1):
            if isinstance(value, str):
                sheet.cell(row, col).data_type = 's'
        link = sheet.cell(row, len(headers))
        link.hyperlink = f'https://docs.google.com/spreadsheets/d/{sid}/edit#gid={gid}&range={address}'
        link.style = 'Hyperlink'


def write_audit_report(path, sid, cell_issues, duplicate_columns=None, duplicate_groups=(), skipped=()):
    workbook = Workbook()
    workbook.remove(workbook.active)
    issue_entries = (((category, name, address, value, reason), gid, address)
                     for category, gid, name, address, value, reason in cell_issues)
    _append_linked_rows(
        workbook, sid, 'Tổng hợp lỗi',
        ['Loại kiểm tra', 'Tên tab', 'Ô', 'Giá trị', 'Lý do lỗi', 'Liên kết Google Sheets'],
        (20, 28, 12, 28, 70, 24),
        issue_entries,
    )
    if duplicate_columns and duplicate_groups:
        dup_entries = (((number, name, row, first, second), gid, f'{duplicate_columns[0]}{row}')
                       for number, group in enumerate(duplicate_groups, start=1)
                       for gid, name, row, first, second in group)
        _append_linked_rows(
            workbook, sid, 'Trùng thừa',
            ['Nhóm trùng', 'Tên tab', 'Hàng', f'Cột {duplicate_columns[0]}',
             f'Cột {duplicate_columns[1]}', 'Liên kết'],
            (14, 28, 10, 32, 70, 20),
            dup_entries,
        )
    save_report(workbook, path, skipped)
