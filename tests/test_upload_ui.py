from pathlib import Path
from types import SimpleNamespace
import tkinter as tk
import pytest
from app import App, POLICY_LABELS


def test_upload_controls_visible_and_selection():
    try:
        app = App()
    except tk.TclError as exc:
        pytest.skip(f'GUI display unavailable: {exc}')
    try:
        app.geometry('1000x650')
        app.update()
        for widget in (app.upload_selected, app.upload_missing, app.stop_btn, app.tree):
            assert widget.winfo_ismapped() and widget.winfo_height() > 15
        app.entries = [SimpleNamespace(path=Path(f'1-{i}.xlsx'), targets=[('Sheet1', f'1-{i}')], status=status, detail='')
                       for i, status in enumerate(('Chưa có', 'Đã có'), 1)]
        app.service = object()
        app.editable = True
        app.scan_state = app.current_scan()
        app.render_files()
        app.update()
        assert app.upload_missing.instate(['!disabled'])
        assert app.upload_selected.instate(['disabled'])
        app.tree.selection_set('0')
        app.update()
        assert app.upload_selected.instate(['!disabled'])
        assert app.upload_selected.cget('text').endswith('(1)')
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
