from datetime import date
from threading import Event
from unittest.mock import Mock

from openpyxl import load_workbook
import pytest

from record_checks import EPOCH, plan_dates, plan_symbol_numbers, write_audit_job_report, write_issue_report
from sheet_ops import RED, parse_cell
from sheet_runner import SheetRunner


TAB = {'sheetId': 0, 'title': '1-1', 'gridProperties': {'rowCount': 1000, 'columnCount': 20}}


def make_grid(values, address):
    row, col = parse_cell(address)
    rows = []
    for value in values:
        if isinstance(value, dict):
            data = value
        elif value is None:
            rows.append({})
            continue
        else:
            field = 'numberValue' if isinstance(value, int) else 'stringValue'
            data = {'userEnteredValue': {field: value}}
        rows.append({'values': [data]})
    return {'startRow': row, 'startColumn': col, 'rowData': rows}, [[]] * row + [['Hồ sơ']] * len(values)


def test_symbol_numbers_increasing_sequence_has_no_errors():
    grid, raw = make_grid(['600/2013', '601/2013', '602/2013', '603/2013', '604', 605], 'B5')
    plan = plan_symbol_numbers(TAB, grid, {'cell': 'B5'}, raw)
    assert not plan.requests
    assert not plan.issues


def test_symbol_numbers_highlights_both_cells_on_inversion_and_equality():
    grid, raw = make_grid(['600/2013', '602/2013', '601/2013', '603/2013', '604', '604/2014'], 'B5')
    plan = plan_symbol_numbers(TAB, grid, {'cell': 'B5'}, raw)
    assert [issue['cell'] for issue in plan.issues] == ['B6', 'B7', 'B9', 'B10']
    assert len(plan.requests) == 2
    for request, (start, end) in zip(plan.requests, [(5, 7), (8, 10)]):
        assert request == {
            'repeatCell': {
                'range': {'sheetId': 0, 'startRowIndex': start, 'endRowIndex': end,
                          'startColumnIndex': 1, 'endColumnIndex': 2},
                'cell': {'userEnteredFormat': {'backgroundColorStyle': {'rgbColor': RED}}},
                'fields': 'userEnteredFormat.backgroundColorStyle',
            }
        }


def test_symbol_numbers_flags_blanks_skips_non_numeric_and_checks_bounds():
    grid, raw = make_grid(['600/2013', None, '   ', 'không rõ', '601/2013'], 'B5')
    plan = plan_symbol_numbers(TAB, grid, {'cell': 'B5'}, raw)
    assert [(issue['cell'], issue['reason']) for issue in plan.issues] == [
        ('B6', 'Ô số, ký hiệu trống.'),
        ('B7', 'Ô số, ký hiệu trống.'),
    ]
    assert len(plan.requests) == 1
    assert plan.requests[0]['repeatCell']['range'] == {
        'sheetId': 0, 'startRowIndex': 5, 'endRowIndex': 7, 'startColumnIndex': 1, 'endColumnIndex': 2
    }
    assert plan_symbol_numbers(TAB, grid, {'cell': 'B1001'}, raw).status == 'BỎ QUA'


def test_dates_normalizes_various_formats_and_skips_month_year():
    serial = (date(2020, 5, 4) - EPOCH).days
    grid, raw = make_grid([
        '1/5/2020',
        '02-05-2020',
        '2020.05.03',
        {'userEnteredValue': {'numberValue': serial},
         'effectiveValue': {'numberValue': serial},
         'formattedValue': '4/5/2020',
         'effectiveFormat': {'numberFormat': {'type': 'DATE'}}},
        '05/2020',
        '5/20',
        '2020',
        '5/5/20',
        '05/05/2020',
    ], 'C5')
    plan = plan_dates(TAB, grid, {'cell': 'C5'}, raw)
    assert not plan.issues
    assert len(plan.requests) == 2
    first_block, second_block = plan.requests
    assert [r['values'][0]['userEnteredValue']['stringValue'] for r in first_block['updateCells']['rows']] == [
        '01/05/2020', '02/05/2020', '03/05/2020', '04/05/2020'
    ]
    assert [r['values'][0]['userEnteredValue']['stringValue'] for r in second_block['updateCells']['rows']] == [
        '05/05/2020'
    ]


def test_dates_flags_blank_cells():
    grid, raw = make_grid(['01/05/2020', None, '  ', '02/05/2020'], 'C5')
    plan = plan_dates(TAB, grid, {'cell': 'C5'}, raw)
    assert [(issue['cell'], issue['reason']) for issue in plan.issues] == [
        ('C6', 'Ô ngày tháng trống.'),
        ('C7', 'Ô ngày tháng trống.'),
    ]
    assert len(plan.requests) == 1
    assert plan.requests[0]['repeatCell']['range'] == {
        'sheetId': 0, 'startRowIndex': 5, 'endRowIndex': 7, 'startColumnIndex': 2, 'endColumnIndex': 3
    }


def test_dates_highlights_both_cells_on_out_of_order_and_flags_invalid_date():
    grid, raw = make_grid(['01/05/2020', '10/05/2020', '5/5/2020', '30/02/2020'], 'C5')
    plan = plan_dates(TAB, grid, {'cell': 'C5'}, raw)
    assert [issue['cell'] for issue in plan.issues] == ['C6', 'C7', 'C8']
    assert 'lớn hơn' in plan.issues[0]['reason']
    assert 'nhỏ hơn' in plan.issues[1]['reason']
    assert 'không hợp lệ' in plan.issues[2]['reason']
    # Edit for 5/5/2020 -> 05/05/2020 plus red highlight for C6:C8
    assert len(plan.requests) == 2
    assert plan.requests[0]['updateCells']['rows'] == [{'values': [{'userEnteredValue': {'stringValue': '05/05/2020'}}]}]
    assert plan.requests[1]['repeatCell']['range'] == {
        'sheetId': 0, 'startRowIndex': 5, 'endRowIndex': 8, 'startColumnIndex': 2, 'endColumnIndex': 3
    }


def test_dates_checks_formula_values_without_overwriting_formula():
    grid, raw = make_grid([
        {'userEnteredValue': {'formulaValue': '=A1'}, 'effectiveValue': {'stringValue': '10/05/2020'},
         'formattedValue': '10/05/2020'},
        '05/05/2020',
    ], 'C5')
    plan = plan_dates(TAB, grid, {'cell': 'C5'}, raw)
    assert [issue['cell'] for issue in plan.issues] == ['C5', 'C6']
    assert len(plan.requests) == 1
    assert 'repeatCell' in plan.requests[0]


@pytest.mark.parametrize(('mode', 'cell', 'values', 'title', 'expected_cells'), [
    ('symbols', 'B5', ['600/2013', '602/2013', '601/2013'], 'Lỗi số, ký hiệu', ['B6', 'B7']),
    ('dates', 'C5', ['10/05/2020', '05/05/2020'], 'Lỗi ngày tháng', ['C5', 'C6']),
])
def test_runner_and_excel_report_for_symbol_and_date_checks(tmp_path, mode, cell, values, title, expected_cells):
    service = Mock()
    runner = SheetRunner(service, 'sid-1', Event(), Mock(), Mock())
    runner.meta = Mock(return_value={0: TAB})
    grid, raw = make_grid(values, cell)
    runner.values = Mock(return_value={0: raw})
    runner.column_data = Mock(return_value={0: grid})

    job = {'sid': 'sid-1', 'account': 'acc', 'mode': mode, 'options': {'cell': cell, 'batch': 100},
           'ids': [0], 'index': 0, 'pending': [], 'results': {}}
    result = runner.run(job, tmp_path / 'job.json', preview=True)
    service.write.assert_not_called()

    report_path = tmp_path / f'{mode}.xlsx'
    write_issue_report(report_path, result, title)
    book = load_workbook(report_path)
    try:
        sheet = book[title]
        assert [sheet.cell(r, 2).value for r in range(2, sheet.max_row + 1)] == expected_cells
    finally:
        book.close()


def test_audit_mode_runs_combined_checks_and_exports_multi_sheet_report(tmp_path):
    service = Mock()
    runner = SheetRunner(service, 'sid-1', Event(), Mock(), Mock())
    runner.meta = Mock(return_value={0: TAB})

    sym_grid, raw = make_grid(['600/2013', '602/2013', '601/2013'], 'B5')
    date_grid, _ = make_grid(['10/05/2020', '5/5/2020', '06/05/2020'], 'C5')
    folio_grid, _ = make_grid(['1-2', '2-5', '5-8'], 'F5')
    att_grid, _ = make_grid(['1,2', '3', '4'], 'H5')
    auth_grid, _ = make_grid([
        {'formattedValue': 'UBND xã Trung Dũng'},
        {'formattedValue': 'UBND xã Khác'},
        {'formattedValue': 'UBND xã Trung Dũng'},
    ], 'E5')

    grids = {'B5': sym_grid, 'C5': date_grid, 'F5': folio_grid, 'H5': att_grid, 'E5': auth_grid}
    runner.values = Mock(return_value={0: raw})
    runner.column_data = Mock(side_effect=lambda tabs, addr, fields: {0: grids[addr]})
    runner.find_duplicates = Mock(return_value=([[(0, '1-1', 5, '600/2013', 'VB 1'), (0, '1-1', 6, '600/2013', 'VB 1')]], []))

    job = {
        'sid': 'sid-1', 'account': 'acc', 'mode': 'audit',
        'options': {
            'batch': 100,
            'checks': {
                'symbols': {'cell': 'B5'},
                'dates': {'cell': 'C5'},
                'folios': {'cell': 'F5'},
                'attachment_codes': {'cell': 'H5', 'highlight_blanks': False},
                'authors': {'cell': 'E5', 'phrase': 'Trung Dũng'},
                'duplicates': {'columns': ['B', 'D'], 'first_row': 5},
            },
        },
        'ids': [0], 'index': 0, 'pending': [], 'results': {},
    }
    result = runner.run(job, tmp_path / 'audit_job.json', preview=True)
    service.write.assert_not_called()

    report_path = tmp_path / 'tong_quat.xlsx'
    write_audit_job_report(report_path, result)
    book = load_workbook(report_path)
    try:
        summary = book['Tổng hợp lỗi']
        rows = [(summary.cell(r, 1).value, summary.cell(r, 3).value) for r in range(2, summary.max_row + 1)]
        assert rows == [
            ('Số, ký hiệu', 'B6'),
            ('Số, ký hiệu', 'B7'),
            ('Ngày tháng', 'C5'),
            ('Ngày tháng', 'C6'),
            ('Tác giả khác xã', 'E6'),
        ]
        dup = book['Trùng thừa']
        assert dup.max_row == 3
    finally:
        book.close()
