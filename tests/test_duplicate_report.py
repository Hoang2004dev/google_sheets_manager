import unicodedata
from threading import Event
from unittest.mock import Mock

import pytest
from openpyxl import load_workbook

from excel_reports import write_duplicate_report
from sheet_runner import SheetRunner, Stopped


def test_pair_matches_across_batches_and_export_preserves_original_rows(tmp_path):
    service = Mock()
    runner = SheetRunner(service, 'report-id', Event(), Mock(), Mock())
    tabs = {i: {'sheetId': i, 'title': f'Tab {i}', 'gridProperties': {'rowCount': 100, 'columnCount': 30}}
            for i in range(12)}
    tabs[0]['title'] = '=Hồ sơ'
    tabs[9]['gridProperties']['columnCount'] = 5
    runner.meta = Mock(return_value=tabs)
    accent = unicodedata.normalize('NFD', 'Hồ sơ')
    columns = {
        (0, 26): ['=QĐ', '=qđ', 'KHÁC', '=QĐ', '=QĐ', '', '', '', '0', '=QĐ'],
        (0, 2):  ['HỒ SƠ', 'Hồ sơ', 'Hồ sơ', 'Ho so', 'Thư', 'Ghi chú', '', ' ', '', ' Hồ sơ '],
        (10, 26): ['=Qđ', '0'],
        (10, 2): [accent, '', 'GHI CHÚ'],
        (11, 26): ['=qđ'], (11, 2): ['hồ sơ'],
    }

    def get_values(spreadsheetId, body, fields):
        assert spreadsheetId == 'report-id'
        assert body['valueRenderOption'] == 'FORMATTED_VALUE' and body['majorDimension'] == 'COLUMNS'
        matches = []
        for item in reversed(body['dataFilters']):
            grid = item['gridRange']
            col = grid['startColumnIndex']
            assert col in (26, 2) and grid['endColumnIndex'] == col + 1 and grid['startRowIndex'] == 8
            pair = (grid['sheetId'], col)
            match = {'dataFilters': [item]}
            if pair in columns:
                match['valueRange'] = {'values': [columns[pair]]}
            matches.append(match)
        request = Mock()
        request.execute.return_value = {'valueRanges': matches}
        return request

    api = runner.api.values.return_value
    api.batchGetByDataFilter.side_effect = get_values
    runner.read = lambda req: req.execute()
    groups, skipped = runner.find_duplicates(list(range(11)), ['AA', 'C'], 9)
    assert [[(r[0], r[2]) for r in group] for group in groups] == [
        [(0, 9), (0, 10), (10, 9)], [(0, 14), (10, 11)], [(0, 17), (10, 10)]]
    assert [name for name, _ in skipped] == ['Tab 9']
    assert api.batchGetByDataFilter.call_count == 2
    service.write.assert_not_called()
    runner.api.batchUpdate.assert_not_called()

    dest = tmp_path / 'bao_cao.xlsx'
    write_duplicate_report(dest, 'report-id', ['AA', 'C'], groups, skipped)
    book = load_workbook(dest)
    try:
        page = book['Trùng thừa']
        assert page.max_row == 8
        assert (page['D1'].value, page['E1'].value) == ('Cột AA', 'Cột C')
        assert page['B2'].value == '=Hồ sơ' and page['B2'].data_type == 's'
        assert page['D2'].value == '=QĐ' and page['D2'].data_type == 's'
        assert page['E3'].value == 'Hồ sơ' and page['E4'].value == accent
        assert page['A4'].value == 1 and page['A5'].value == 2
        assert page['F4'].hyperlink.target == 'https://docs.google.com/spreadsheets/d/report-id/edit#gid=10&range=AA9'
        assert book['Tab chưa kiểm tra']['A2'].value == 'Tab 9'
    finally:
        book.close()


def test_no_duplicates_report_and_cancelled_read(tmp_path):
    dest = tmp_path / 'bao_cao.xlsx'
    write_duplicate_report(dest, 'id', ['B', 'D'], [], [])
    book = load_workbook(dest)
    try:
        assert book.sheetnames == ['Trùng thừa'] and book.active.max_row == 1
    finally:
        book.close()
    stop = Event()
    stop.set()
    runner = SheetRunner(Mock(), 'id', stop, Mock(), Mock())
    with pytest.raises(Stopped):
        runner.find_duplicates([1], ['B', 'D'], 5)
    runner.service.write.assert_not_called()
