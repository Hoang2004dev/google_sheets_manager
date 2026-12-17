from copy import deepcopy
from datetime import date
from threading import Event
from unittest.mock import Mock

import pytest

from sheet_ops import RED, attachment_code_update, plan_attachment_codes
from sheet_runner import SheetRunner


def text_cell(text):
    return {'userEnteredValue': {'stringValue': text}}


@pytest.mark.parametrize('text', [
    '1, 4, 2, 5', '1, 2, QĐ', '1, 2', '1, 2, 3,  6 ', '1, Giấy trích lục, 5',
    '1a', '1a, 3, 4', '1, 3, 4, 7, 11', '11',
])
def test_valid_codes_need_no_write(text):
    assert attachment_code_update(text_cell(text)) is None


@pytest.mark.parametrize(('text', 'expected'), [
    ('1, 3, 2004', '1, 3, 4'), ('1 2', '1, 2'), ('1,3,4,7,11', '1, 3, 4, 7, 11'),
    ('1 3 4 7 11', '1, 3, 4, 7, 11'), ('1Giấy trích lục 5', '1, Giấy trích lục, 5'),
    ('1a 11', '1a, 11'), ('1QĐ2', '1, QĐ, 2'),
])
def test_repairs_are_idempotent(text, expected):
    assert attachment_code_update(text_cell(text)) == expected
    assert attachment_code_update(text_cell(expected)) is None


def test_dates_use_display_order_and_validate_the_year():
    cell = {'userEnteredValue': {'numberValue': (date(2004, 3, 1) - date(1899, 12, 30)).days},
            'effectiveFormat': {'numberFormat': {'type': 'DATE'}}}
    assert attachment_code_update({**cell, 'formattedValue': '01/03/2004'}) == '1, 3, 4'
    assert attachment_code_update({**cell, 'formattedValue': '3/1/04'}) == '3, 1, 4'
    assert attachment_code_update({**cell, 'formattedValue': '01/03/2024'}) is None
    assert attachment_code_update(text_cell('1, 3, 2024')) is None


@pytest.mark.parametrize('highlight', [False, True])
def test_preview_and_write_attachment_codes(tmp_path, highlight):
    service = Mock()
    runner = SheetRunner(service, 'project', Event(), Mock(), Mock())
    tab = {'sheetId': 7, 'title': "A'B", 'gridProperties': {'rowCount': 100, 'columnCount': 30}}
    small_tab = {**tab, 'sheetId': 8, 'title': 'C', 'gridProperties': {'rowCount': 5, 'columnCount': 8}}
    meta = {'sheets': [{'properties': p} for p in (tab, small_tab)]}
    cells = [
        text_cell('1,2'), text_cell('1a 11'), {},
        {'userEnteredValue': {'formulaValue': '=12'}, 'formattedValue': '12'},
        {'effectiveValue': {'numberValue': 12}}, text_cell('1, 3, 4, 7, 11'), text_cell('1, 3, 2004'),
        text_cell('không có'), text_cell('   '),
        {'userEnteredValue': {'formulaValue': '=""'}, 'effectiveValue': {'stringValue': ''}},
    ]
    grid = {'startRow': 8, 'startColumn': 26, 'rowData': [{'values': [c]} for c in cells]}
    data = {'sheets': [{'properties': {'sheetId': 7}, 'data': [grid]}]}
    used_rows = {'valueRanges': [{'values': [['hồ sơ']] * 20}]}
    reads = [meta, used_rows, data] if highlight else [meta, data]
    runner.read = Mock(side_effect=reads * 2)
    job = {'mode': 'attachment_codes', 'options': {'cell': 'AA9'}, 'ids': [7, 8],
           'index': 0, 'pending': [], 'results': {}}
    if highlight:
        job['options']['highlight_blanks'] = True
    path = tmp_path / 'job.json'
    preview = runner.run(deepcopy(job), path, preview=True)
    assert preview['results']['7']['status'] == 'DỰ KIẾN'
    assert 'chuẩn hóa 3 ô' in preview['results']['7']['detail']
    if highlight:
        assert 'tô đỏ 4 ô trống' in preview['results']['7']['detail']
    else:
        assert 'tô đỏ' not in preview['results']['7']['detail']
    assert preview['results']['8']['status'] == 'BỎ QUA'
    service.write.assert_not_called()
    assert not path.exists()

    result = runner.run(job, path)
    assert result['results']['7']['status'] == 'OK'
    read_args = runner.api.get.call_args.kwargs
    assert read_args['ranges'] == ["'A''B'!AA9:AA"]
    assert 'formattedValue' in read_args['fields'] and 'numberFormat(type)' in read_args['fields']
    service.write.assert_called_once()
    requests = runner.api.batchUpdate.call_args.kwargs['body']['requests']
    writes = [req['updateCells'] for req in requests if 'updateCells' in req]
    assert [w['start'] for w in writes] == [
        {'sheetId': 7, 'rowIndex': 8, 'columnIndex': 26},
        {'sheetId': 7, 'rowIndex': 14, 'columnIndex': 26},
    ]
    assert all(w['fields'] == 'userEnteredValue' for w in writes)
    assert [w['rows'] for w in writes] == [
        [{'values': [text_cell('1, 2')]}, {'values': [text_cell('1a, 11')]}],
        [{'values': [text_cell('1, 3, 4')]}],
    ]
    colors = [req['repeatCell'] for req in requests if 'repeatCell' in req]
    expected_ranges = [(10, 11), (16, 17), (18, 20)] if highlight else []
    assert [req['range'] for req in colors] == [
        {'sheetId': 7, 'startRowIndex': start, 'endRowIndex': end,
         'startColumnIndex': 26, 'endColumnIndex': 27}
        for start, end in expected_ranges
    ]
    for req in colors:
        assert req['fields'] == 'userEnteredFormat.backgroundColorStyle'
        assert req['cell'] == {'userEnteredFormat': {'backgroundColorStyle': {'rgbColor': RED}}}
    if not highlight:
        runner.api.values.assert_not_called()


def test_empty_code_column_and_empty_sheet():
    tab = {'sheetId': 7, 'title': '1-1', 'gridProperties': {'rowCount': 100, 'columnCount': 8}}
    options = {'cell': 'H5', 'highlight_blanks': True}
    assert not plan_attachment_codes(tab, {}, options, []).requests
    raw = [[], [], [], ['STT'], ['hồ sơ'], [], ['hồ sơ']]
    plan = plan_attachment_codes(tab, {}, options, raw)
    assert 'tô đỏ 3 ô trống' in plan.detail
    request, = plan.requests
    assert request['repeatCell']['range'] == {
        'sheetId': 7, 'startRowIndex': 4, 'endRowIndex': 7,
        'startColumnIndex': 7, 'endColumnIndex': 8,
    }
