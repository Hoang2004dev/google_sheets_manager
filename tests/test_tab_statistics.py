import tkinter as tk
from tkinter import ttk
from unittest.mock import Mock, patch

import pytest

import app as mod
from google_service import GoogleService
from project_tools import tab_color, tab_statistics


def test_metadata_reads_theme_rgb_legacy_black_and_uncolored_tabs():
    sheets = Mock()
    api = sheets.spreadsheets.return_value
    api.get.return_value.execute.return_value = {
        'properties': {'title': 'Dự án', 'spreadsheetTheme': {'themeColors': [
            {'colorType': 'ACCENT1', 'color': {'rgbColor': {'red': 1}}}]}},
        'sheets': [{'properties': {'title': name, 'sheetId': i, **style}} for i, (name, style) in enumerate([
            ('02-005', {'tabColorStyle': {'themeColor': 'ACCENT1'}, 'tabColor': {'green': 1}}),
            ('1', {'tabColorStyle': {'rgbColor': {'red': 1}}}),
            ('12-01', {'tabColor': {}}), ('7', {}), ('Ghi chú', {'hidden': True}),
            ('Mẫu 999', {'tabColorStyle': {'rgbColor': {'red': 1, 'green': 1, 'blue': 1}}}),
        ])],
    }
    name, tabs = GoogleService(sheets, None).metadata('id')
    assert name == 'Dự án'
    fields = api.get.call_args.kwargs['fields']
    assert 'tabColorStyle' in fields and 'spreadsheetTheme' in fields
    assert [tab_color(p) for p in tabs.values()] == ['#FF0000', '#FF0000', '#000000', None, None, '#FFFFFF']
    colors, last, missing = tab_statistics(tabs.values())
    assert colors == {'#FF0000': 2, '#000000': 1, None: 2, '#FFFFFF': 1}
    assert last == 7 and missing == [(2, 4), (6, 6)]


def test_missing_numbers_include_leading_gaps_and_handle_large_ranges():
    tabs = [{'title': name} for name in ('2 – 0003', '3', '0000', '3-5-6', 'Tóm tắt 99', '6-1000000000')]
    assert tab_statistics(tabs) == ({None: 6}, 1000000000, [(1, 2), (4, 999999999)])
    assert tab_statistics([{'title': 'Mẫu'}]) == ({None: 1}, 0, [])
    assert tab_statistics([{'title': '1-1'}, {'title': '2'}])[2] == []


def test_statistics_action_refreshes_swatches_and_reports_the_selected_scope(tmp_path):
    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            tabs = {'1': {'title': '1', 'sheetId': 4}, '2-3': {'title': '2-3', 'sheetId': 5},
                    '2': {'title': '2', 'sheetId': 6}}
            app.service = Mock()
            app.apply_access('project', ('Sổ', tabs, False, 'Chỉ xem'))
            app.update_buttons()
            assert app.remote_tree.item('4', 'text') == 'Không màu'
            app.manage_toggle.invoke()
            app.scope.set('Tab đã chọn')
            app.remote_tree.selection_set('4', '5')
            app.mode.set('Thống kê màu và hồ sơ thiếu')
            app.update()
            frame = next(frame for frame, modes in app.manage_options if app.mode.get() in modes)
            button = next(w for w in frame.winfo_children() if isinstance(w, ttk.Button))
            assert button.winfo_ismapped() and not button.instate(['disabled'])
            fresh = {**tabs, '1': {**tabs['1'], 'tabColorStyle': {'rgbColor': {'red': 1}}}}
            app.service.access.return_value = ('Sổ', fresh, False, 'Chỉ xem')
            with patch.object(app, 'launch', side_effect=lambda work, done, *_: done(work())):
                button.invoke()
            assert app.remote_tree.heading('#0', 'text') == 'Màu tab'
            assert app.remote_tree.item('4', 'text') == 'Đỏ'
            assert '#FF0000' in app.remote_tree.item('4', 'tags')
            assert app.tab_swatches['#FF0000'].get(5, 5) == (255, 0, 0)
            assert app.remote_tree.selection() == ('4', '5')
            dialog = next(w for w in app.winfo_children() if isinstance(w, tk.Toplevel))
            panel, = dialog.winfo_children()
            body = next(w for w in panel.winfo_children() if isinstance(w, tk.Text))
            text = body.get('1.0', 'end-1c')
            assert '1 sheet màu Đỏ (#FF0000)' in text and '1 sheet không màu' in text
            assert 'Thiếu 1 số hồ sơ' in text and text.endswith('\n2')
            app.service.write.assert_not_called()
        finally:
            app.destroy()
