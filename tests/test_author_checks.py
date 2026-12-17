from threading import Event
import unicodedata
from unittest.mock import Mock

from openpyxl import load_workbook

from excel_reports import write_cell_issue_report
from sheet_ops import RED
from sheet_runner import SheetRunner, Stopped


def test_author_report_checks_display_text_and_blanks_only_through_last_record(tmp_path):
    service = Mock()
    runner = SheetRunner(service, 'project-id', Event(), Mock(), Mock())
    tab = {'sheetId': 7, 'title': 'Hồ sơ', 'gridProperties': {'rowCount': 1000, 'columnCount': 30}}
    narrow = {**tab, 'sheetId': 8, 'title': 'Tab hẹp', 'gridProperties': {'rowCount': 100, 'columnCount': 6}}
    runner.meta = Mock(return_value={7: tab, 8: narrow})
    raw = [[]] * 8 + [['văn bản']] * 6 + [[], []]
    runner.values = Mock(return_value={7: raw})
    values = ['UBND XÃ TRUNG DŨNG', 'UBND xã Trung Dung', None,
              unicodedata.normalize('NFD', 'HĐND Trung Dũng'), '=Tên tác giả']
    grid = {'startRow': 8, 'startColumn': 26, 'rowData': [
        {'values': [{'formattedValue': text}]} if text is not None else {} for text in values]}
    runner.column_data = Mock(return_value={7: grid})
    issues, skipped = runner.find_author_issues([7, 8], 'AA9', ' Trung Dũng ')
    runner.column_data.assert_called_once_with([tab], 'AA9', 'formattedValue')
    assert [issue[2] for issue in issues] == ['AA10', 'AA11', 'AA13', 'AA14']
    assert issues[0][3:] == ('UBND xã Trung Dung', 'Thiếu cụm từ “Trung Dũng”.')
    assert issues[-1][3:] == ('', 'Ô tác giả trống.')
    assert [name for name, _ in skipped] == ['Tab hẹp']
    path = tmp_path / 'tac_gia.xlsx'
    write_cell_issue_report(path, 'project-id', 'Tác giả khác xã', issues, skipped)
    book = load_workbook(path)
    try:
        sheet = book['Tác giả khác xã']
        assert sheet.max_row == 5 and sheet['D2'].value == issues[0][4]
        assert sheet['C4'].value == '=Tên tác giả' and sheet['C4'].data_type == 's'
        assert sheet['E5'].hyperlink.target.endswith('#gid=7&range=AA14')
        assert book['Tab chưa kiểm tra']['A2'].value == 'Tab hẹp'
    finally:
        book.close()
    service.write.assert_not_called()


def test_red_whole_rows_and_single_column_only_touch_background():
    runner = SheetRunner(Mock(), 'project-id', Event(), Mock(), Mock())
    runner.write = Mock()
    assert runner.highlight_rows({}, None) == 0
    runner.write.assert_not_called()
    for column in (None, 0, 26):
        assert runner.highlight_rows({0: [9, 5, 6], 11: [5]}, column) == 4
        batch, = runner.write.call_args.args
        expected = [(0, 4, 6), (0, 8, 9), (11, 4, 5)]
        assert len(batch) == len(expected)
        for request, (gid, start, end) in zip(batch, expected):
            area = {'sheetId': gid, 'startRowIndex': start, 'endRowIndex': end}
            if column is not None:
                area.update(startColumnIndex=column, endColumnIndex=column + 1)
            assert request == {'repeatCell': {'range': area, 'fields': 'userEnteredFormat.backgroundColorStyle',
                               'cell': {'userEnteredFormat': {'backgroundColorStyle': {'rgbColor': RED}}}}}


def test_cancel_between_formatting_batches_returns_confirmed_count():
    runner = SheetRunner(Mock(), 'project-id', Event(), Mock(), Mock())
    runner.write = Mock(side_effect=[None, Stopped()])
    assert runner.highlight_rows({7: list(range(5, 2410, 2))}) == 1200
    assert [len(call.args[0]) for call in runner.write.call_args_list] == [1200, 3]
