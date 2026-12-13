from pathlib import Path
from types import SimpleNamespace
import json
import tkinter as tk
import pytest
from app import App, POLICY_LABELS


@pytest.mark.parametrize('size', ['1000x650', '800x560'])
def test_upload_controls_visible_and_selection(size):
    try:
        app = App()
    except tk.TclError as exc:
        pytest.skip(f'GUI display unavailable: {exc}')
    try:
        app.geometry(size)
        app.update()
        app.entries = [SimpleNamespace(path=Path(f'1-{i}.xlsx'), targets=[('Sheet1', f'1-{i}')], status=status, detail='')
                       for i, status in enumerate(('Chưa có', 'Đã có'), 1)]
        app.service = object()
        app.editable = True
        app.scan_state = app.current_scan()
        app.render_files()
        app.update()
        for button in (app.upload_selected, app.upload_missing, app.stop_btn):
            assert button.winfo_ismapped()
            assert button.winfo_width() >= button.winfo_reqwidth()
            assert button.winfo_height() >= button.winfo_reqheight()
            right = button.winfo_rootx() + button.winfo_width()
            assert right <= button.master.winfo_rootx() + button.master.winfo_width()
        _, top, _, height = app.tree.bbox('0')
        assert top + height <= app.tree.winfo_height()
        assert app.upload_missing.instate(['!disabled'])
        assert app.upload_selected.instate(['disabled'])
        app.tree.selection_set('0')
        app.update()
        assert app.upload_selected.instate(['!disabled'])
        assert app.upload_selected.cget('text').endswith('(1)')
        app.query.set('không có kết quả')
        app.update()
        assert app.empty_files.winfo_ismapped()
        assert app.selected == {0}
        assert '1 ngoài bộ lọc' in app.summary.get()
        app.query.set('')
        app.update()
        assert app.tree.selection() == ('0',)
        app.tree.selection_set('1')
        app.update()
        assert app.upload_selected.instate(['disabled'])
        app.policy.set(list(POLICY_LABELS)[1])
        assert app.upload_selected.instate(['!disabled'])
        app.busy = True
        app.update_buttons()
        assert app.upload_selected.instate(['disabled'])
    finally:
        app.destroy()


def test_zoom_scales_controls_and_restores_setting(monkeypatch, tmp_path):
    config = tmp_path / 'config.json'
    monkeypatch.setattr('app.CONFIG', config)
    try:
        app = App()
    except tk.TclError as exc:
        pytest.skip(f'GUI display unavailable: {exc}')
    try:
        app.geometry('800x560')
        app.update()
        menu = app.nametowidget(app.zoom_button.cget('menu'))
        choice = next(i for i in range(menu.index('end') + 1) if menu.entrycget(i, 'label') == '125%')
        if menu.entrycget(choice, 'state') == 'disabled':
            pytest.skip('Display too small for 125% zoom')
        text_size = app.text_font.cget('size')
        button_height = app.upload_selected.winfo_reqheight()
        menu.invoke(choice)
        app.update()
        assert app.text_font.cget('size') < text_size
        assert app.upload_selected.winfo_reqheight() > button_height
        assert app.zoom_button.cget('text') == 'Cỡ 125%'
        app.save_config()
        assert json.loads(config.read_text(encoding='utf-8'))['ui_zoom'] == 125
    finally:
        app.destroy()

    restored = App()
    try:
        assert restored.zoom.get() == 125
        assert restored.zoom_button.cget('text') == 'Cỡ 125%'
        restored.set_zoom(0)
        assert restored.zoom_button.cget('text') == 'Cỡ tự động'
    finally:
        restored.destroy()


def test_large_file_search_coalesces_and_preserves_hidden_selection(monkeypatch):
    from unittest.mock import Mock

    try:
        app = App()
    except tk.TclError as exc:
        pytest.skip(str(exc))
    try:
        app.entries = [SimpleNamespace(path=Path(f'tep-{i}.xlsx'), targets=[('Sheet1', f'{i}')],
                                       status='Chưa có', detail='') for i in range(600)]
        app.sid = 'project'
        summaries = Mock(return_value=({}, {}))
        monkeypatch.setattr(app.history, 'summaries', summaries)
        app.render_files()
        app.tree.selection_set('0')
        app.update()

        ran = tk.BooleanVar(app, value=False)
        original = app.filter_files

        def finish_filter():
            original()
            ran.set(True)

        wrapped = Mock(side_effect=finish_filter)
        monkeypatch.setattr(app, 'filter_files', wrapped)
        app.query.set('tep-2')
        app.query.set('tep-52')
        app.query.set('tep-529.xlsx')
        app.update_idletasks()
        wrapped.assert_not_called()
        timeout = app.after(1000, lambda: ran.set(True))
        app.wait_variable(ran)
        app.after_cancel(timeout)

        wrapped.assert_called_once()
        assert app.tree.get_children() == ('529',)
        assert app.tree.exists('0')
        assert app.selected == {0}
        summaries.assert_called_once_with('project')
    finally:
        app.destroy()
