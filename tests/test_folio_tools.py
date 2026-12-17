from copy import deepcopy
from threading import Event
from unittest.mock import Mock

from openpyxl import load_workbook
import pytest

from folio_tools import plan_folios, write_folio_report
from sheet_ops import parse_cell, RED
from sheet_runner import SheetRunner


TAB = {'sheetId': 0, 'title': "=Hồ sơ 'A'", 'gridProperties': {'rowCount': 1000, 'columnCount': 40}}


def inputs(values, address):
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


def plan_for(values, address='F5'):
    grid, raw = inputs(values, address)
    return plan_folios(TAB, grid, {'cell': address}, raw)


def test_valid_ranges_and_cutoff():
    assert not plan_for(['1-2', '2-5', '5-8', '10-56', '56-500']).requests
    assert not plan_for([]).requests
    assert plan_for([], 'AA1001').status == 'BỎ QUA'


@pytest.mark.parametrize('values', [
    ['2-5', '5-9'], ['2-5', '6-9'], ['2-5', '8-9'], ['80-82', '83-84'],
    ['59-76', '77-80', 89], ['497-500', 500], [17],
])
def test_valid_ranges_and_final_single_need_no_changes(values):
    plan = plan_for(values)
    assert not plan.requests
    assert not plan.issues


def test_normalizes_series_and_second_run_is_clean():
    plan = plan_for([1, '2', 5])
    assert not plan.issues
    update, = plan.requests
    values = [r['values'][0]['userEnteredValue']['stringValue'] for r in update['updateCells']['rows']]
    assert values == ['1-2', '2-5']
    assert update['updateCells']['fields'] == 'userEnteredValue'
    assert not plan_for([*values, 5]).requests


@pytest.mark.parametrize(('values', 'expected'), [
    (['45-20', '54-60'], ['45-53']),
    (['45-20', '46-49'], ['45-45']),
    (['45-20', '54-30', 61], ['45-53', '54-60']),
])
def test_reversed_range_ends_one_before_next_start(values, expected):
    plan = plan_for(values, 'AA9')
    assert not plan.issues
    request, = plan.requests
    update = request['updateCells']
    assert update['start'] == {'sheetId': 0, 'rowIndex': 8, 'columnIndex': 26}
    assert update['rows'] == [{'values': [{'userEnteredValue': {'stringValue': v}}]} for v in expected]
    assert not plan_for([*expected, values[-1]], 'AA9').requests


def test_final_single_exemption_stops_at_last_document_row():
    grid, raw = inputs(['77-80', 89], 'F5')
    assert not plan_folios(TAB, grid, {'cell': 'F5'}, raw + [[], []]).requests
    plan = plan_folios(TAB, grid, {'cell': 'F5'}, raw + [['văn bản tiếp theo']])
    assert [issue['cell'] for issue in plan.issues] == ['F6', 'F7']


@pytest.mark.parametrize(('values', 'bad'), [
    (['2-5', '4-8', '9-4'], {'F6': 'nhỏ hơn', 'F7': 'nhỏ hơn'}),
    (['59-76', '77-80', 79], {'F7': 'nhỏ hơn'}),
    (['1-500', '500-501'], {'F6': '500'}),
    (['1-2', None, '   ', 'abc', 502], {'F6': 'trống', 'F7': 'trống', 'F8': 'định dạng', 'F9': '500'}),
    (['497-500', 501], {'F6': '500'}),
    ([1, None, '3-5'], {'F5': 'Thiếu mốc', 'F6': 'trống'}),
    (['45-20', None, '54-60'], {'F5': 'nhỏ hơn', 'F6': 'trống'}),
    (['45-20', '45-60'], {'F5': 'nhỏ hơn'}),
    (['45-20', '501-510'], {'F5': 'nhỏ hơn', 'F6': '500'}),
    (['40-48', '45-20', '54-60'], {'F6': 'nhỏ hơn'}),
    ([{'userEnteredValue': {'formulaValue': '=A1'}, 'effectiveValue': {'stringValue': '45-20'}},
      '54-60'], {'F5': 'nhỏ hơn'}),
])
def test_invalid_cells_are_red_and_have_actionable_reasons(values, bad):
    plan = plan_for(values)
    issues = {issue['cell']: issue['reason'] for issue in plan.issues}
    assert issues.keys() == bad.keys()
    assert all(reason in issues[address] for address, reason in bad.items())
    marked = []
    for req in plan.requests:
        color = req['repeatCell']
        assert color['fields'] == 'userEnteredFormat.backgroundColorStyle'
        assert color['cell']['userEnteredFormat']['backgroundColorStyle']['rgbColor'] == RED
        area = color['range']
        assert (area['startColumnIndex'], area['endColumnIndex']) == (5, 6)
        marked.extend(f'F{r + 1}' for r in range(area['startRowIndex'], area['endRowIndex']))
    assert marked == list(bad)


def test_formulas_and_spilled_results_are_checked_without_overwriting():
    formula = {'userEnteredValue': {'formulaValue': '=A1'}, 'effectiveValue': {'stringValue': '1-2'}}
    spill = {'effectiveValue': {'numberValue': 2}, 'formattedValue': '2'}
    plan = plan_for([formula, spill, '4-8'])
    assert [issue['cell'] for issue in plan.issues] == ['F6']
    assert 'công thức' in plan.issues[0]['reason']
    assert not any('updateCells' in req for req in plan.requests)
    assert not plan_for([formula, spill]).requests


def test_blank_folio_cells_are_colored_and_exported_to_last_document(tmp_path):
    formula = {'userEnteredValue': {'formulaValue': '=""'}}
    grid, raw = inputs(['1-2', formula, '  '], 'F5')
    raw.extend([['Văn bản cuối'], []])
    plan = plan_folios(TAB, grid, {'cell': 'F5'}, raw)
    color, = plan.requests
    assert color['repeatCell']['range'] == {'sheetId': 0, 'startRowIndex': 5, 'endRowIndex': 8,
                                           'startColumnIndex': 5, 'endColumnIndex': 6}
    assert color['repeatCell']['cell']['userEnteredFormat']['backgroundColorStyle']['rgbColor'] == RED
    path = tmp_path / 'so_to_trong.xlsx'
    write_folio_report(path, {'sid': 'project', 'results': {'0': {'status': 'OK', 'name': '1', 'issues': plan.issues}}})
    book = load_workbook(path)
    try:
        sheet = book['Lỗi số tờ']
        assert [(sheet.cell(r, 2).value, sheet.cell(r, 4).value) for r in range(2, sheet.max_row + 1)] == [
            (address, 'Ô số tờ trống.') for address in ('F6', 'F7', 'F8')]
        assert sheet['E4'].hyperlink.target.endswith('#gid=0&range=F8')
    finally:
        book.close()


def test_sheets_preview_apply_and_xlsx_export(tmp_path):
    grid, raw = inputs([1, '2-5', '4-8', None, '=ABC', None, '45-20', '54-60', '77-80', 89], 'AA9')
    service = Mock()
    runner = SheetRunner(service, 'my-file', Event(), Mock(), Mock())
    unavailable = {**TAB, 'sheetId': 2, 'title': 'Tab ngắn', 'gridProperties': {'rowCount': 5, 'columnCount': 6}}
    runner.meta = Mock(return_value={0: TAB, 2: unavailable})
    runner.values = Mock(return_value={0: raw})
    runner.column_data = Mock(return_value={0: grid})
    job = dict(sid='my-file', ids=[0, 2], options={'cell': 'AA9'}, mode='folios', results={}, pending=[], index=0)
    path = tmp_path / 'job.json'
    report = runner.run(deepcopy(job), path, preview=True)
    service.write.assert_not_called()
    runner.column_data.assert_called_once()
    assert runner.column_data.call_args.args[:2] == ([TAB], 'AA9')
    assert not path.exists()
    dest = tmp_path / 'loi.xlsx'
    write_folio_report(dest, report)
    with dest.open('rb') as stream:
        workbook = load_workbook(stream)
        sheet = workbook['Lỗi số tờ']
        assert sheet.max_row == 5
        assert [sheet.cell(row, 2).value for row in range(2, 6)] == ['AA11', 'AA12', 'AA13', 'AA14']
        assert sheet['A2'].value == TAB['title'] and sheet['A2'].data_type == 's'
        assert sheet['C4'].value == '=ABC' and sheet['C4'].data_type == 's'
        assert 'nhỏ hơn' in sheet['D2'].value
        assert sheet['E2'].hyperlink.target == 'https://docs.google.com/spreadsheets/d/my-file/edit#gid=0&range=AA11'
        assert workbook['Tab chưa kiểm tra']['A2'].value == 'Tab ngắn'
        workbook.close()
    result = runner.run(job, path, preview=False)
    service.write.assert_called_once()
    assert result['results']['0']['issues'] == report['results']['0']['issues']
    assert path.exists()
