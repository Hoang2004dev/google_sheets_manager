import tkinter as tk
from pathlib import Path
from unittest.mock import patch
import pytest
import app as mod


def test_project_interface(tmp_path):
    with patch.multiple(mod,DATA=tmp_path,CONFIG=tmp_path/'config.json',TOKEN=tmp_path/'token.json',LOG=tmp_path/'activity.log'):
        try: a=mod.App()
        except tk.TclError as e: pytest.skip(str(e))
        try:
            sid='abcdefghijklmnopqrstuv'; a.projects[sid]={'name':'Hiệp Hòa','link':'https://docs.google.com/spreadsheets/d/'+sid+'/edit','folder':'Excel'}
            a.refresh_project_combo(); a.activate_project(sid,False)
            assert Path(a.folder.get()).is_dir()
            a.project.data['catalog']={'versions':['01','02'],'records':[{'base':'1-1','aliases':{'01':'1-1','02':'1-2'},'title':'test','temp':'ABC'}]}
            a.update_catalog_versions(); a.catalog_target.set('02')
            a.notebook.select(a.catalog_tab)
            a.apply_access(sid,('Test',{'1-1':{'sheetId':123,'title':'1-1','index':0,'gridProperties':{'rowCount':100,'columnCount':7}}},True,'OK'))
            assert a.catalog_tree.get_children()==('g123',)
            vals=a.catalog_tree.item('g123','values'); assert vals[0]=='1-1' and vals[6]=='1-2' and vals[1]
            a.project.bind('123','1-1'); a.apply_access(sid,('Test',{'1-2':{'sheetId':123,'title':'1-2','index':0,'gridProperties':{'rowCount':100,'columnCount':7}}},True,'OK'))
            assert a.catalog_tree.item('g123','values')[1]==vals[1]
            assert a.project.data['history'][-1]['before']=='1-1'
            a.update()
        finally: a.destroy()


def test_migrates_linux_config_without_moving_excel_files(tmp_path):
    import json

    external = tmp_path / 'existing-excel'
    external.mkdir()
    excel = external / '1-1.xlsx'
    excel.write_bytes(b'original')
    sid = 'abcdefghijklmnopqrstuv'
    config = tmp_path / 'config.json'
    config.write_text(json.dumps({'link': sid, 'folder': str(external), 'recursive': True,
                                  'all_tabs': True, 'ui_zoom': 100}), encoding='utf-8')

    with patch.multiple(mod, DATA=tmp_path, CONFIG=config, TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            assert app.project.root.name == sid
            assert app.folder.get() == str(external)
            assert app.recursive.get() and app.all_tabs.get()
            assert app.zoom.get() == 100
            assert excel.read_bytes() == b'original'
            app.apply_access(sid, ('Project', {'a': {'sheetId': 1, 'title': 'a'}}, True, 'OK'))
            app.link.set('zyxwvutsrqponmlkjihg')
            assert app.project is None and app.sid is None and not app.remote
            app.activate_project(sid, refresh=False)
            assert app.folder.get() == str(external)
        finally:
            app.destroy()


def test_sync_keeps_tables_on_identical_response_and_updates_on_rename(tmp_path):
    from unittest.mock import Mock
    from core import Entry

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            sid = 'abcdefghijklmnopqrstuv'
            app.projects[sid] = {'name': 'Dự án', 'link': sid, 'folder': 'Excel'}
            app.activate_project(sid, refresh=False)
            app.local_scan = app.current_scan()[1:4]
            app.entries = [Entry(tmp_path/'1-1.xlsx', [('Sheet1', '1-1')])]
            tab = {'sheetId': 5, 'title': '1-1'}
            current = ('Dự án', {'1-1': tab}, True, 'Có quyền chỉnh sửa')
            app.accept_sync(sid, current)
            guid = app.project.data['bindings']['5']['guid']
            app.remote_tree.selection_set('5')
            assert app.entries[0].status == 'Đã có'

            render_tabs = Mock(wraps=app.render_remote)
            render_files = Mock(wraps=app.render_files)
            save = Mock(wraps=app.project.save)
            with patch.multiple(app, render_remote=render_tabs, render_files=render_files):
                with patch.object(app.project, 'save', save):
                    app.mark_sync_error()
                    assert not app.editable and app.scan_state is None
                    assert app.remote_tree.selection() == ('5',)
                    app.accept_sync(sid, current)
                    assert app.editable and app.scan_state == app.current_scan()
                    render_tabs.assert_not_called()
                    render_files.assert_not_called()
                    save.assert_not_called()

                    renamed = ('Dự án', {'1-2': {**tab, 'title': '1-2'}}, True, 'Có quyền chỉnh sửa')
                    app.accept_sync(sid, renamed)
                    render_tabs.assert_called_once()
                    render_files.assert_called_once()
                    save.assert_called_once()
                    assert app.entries[0].status == 'Chưa có'
                    assert app.remote_tree.selection() == ('5',)
                    assert app.remote_tree.set('5', 'name') == '1-2'
                    assert app.project.data['bindings']['5']['guid'] == guid
        finally:
            app.destroy()


def test_remote_search_leaves_histories_until_opened(tmp_path):
    from unittest.mock import Mock

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            sid = 'abcdefghijklmnopqrstuv'
            app.projects[sid] = {'name': 'Dự án', 'link': sid, 'folder': 'Excel'}
            app.activate_project(sid, refresh=False)
            app.history.add(sid, 'google', '1-1.xlsx', '1-1', 'skip', 'Thành công')
            events = Mock(wraps=app.history.rows)
            with patch.object(app.history, 'rows', events):
                app.apply_access(sid, ('Dự án', {'1-1': {'sheetId': 5, 'title': '1-1'}}, True, 'OK'))
                app.remote_query.set('không khớp')
                app.update()
                assert app.remote_tree.get_children() == ()
                assert app.remote_tree.exists('5')
                events.assert_not_called()
                assert app.project_history_tree.get_children() == ()

                app.notebook.select(app.project_history_tab)
                app.update()
                assert len(app.project_history_tree.get_children()) == 1
                events.assert_not_called()
                app.notebook.select(app.upload_history_tab)
                app.update()
                assert len(app.history_tree.get_children()) == 1
                events.assert_called_once_with(sid)
        finally:
            app.destroy()


def test_project_tab_manages_saved_projects_without_leaving_view(tmp_path):
    from types import SimpleNamespace

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.geometry('800x560')
            first, second = 'first-project-1234567', 'second-project-1234567'
            app.notebook.select(app.project_tab)
            app.update()
            assert app.notebook.tab(app.project_tab, 'text') == 'Dự án'
            assert not app.setup_area.winfo_ismapped()
            assert app.empty_projects.winfo_ismapped()
            assert app.activate_project_button.instate(['disabled'])

            for sid, name in ((first, 'Hồ sơ A'), (second, 'Hồ sơ B')):
                with patch('project_ui.simpledialog.askstring', side_effect=[sid, name]):
                    app.add_project()
            assert app.project_tree.get_children() == (first, second)
            assert app.project_tree.set(second, 'state') == 'Đang dùng'
            second_folder = Path(app.folder.get())
            assert second_folder.is_dir()

            app.service = SimpleNamespace(access=lambda sid: ('Hồ sơ', {}, True, 'OK'))
            app.project_tree.selection_set(first)
            app.update()
            assert app.activate_project_button.instate(['!disabled'])
            with patch.object(app, 'launch', side_effect=lambda work, done, *args, **kwargs: done(work())):
                app.activate_project_button.invoke()
            assert app.project.root.name == first
            assert app.project_tree.set(first, 'state') == 'Đang dùng'
            assert app.notebook.select() == str(app.project_tab)

            app.project_tree.selection_set(second)
            app.update()
            with patch('project_ui.simpledialog.askstring', return_value='Hồ sơ lưu'):
                app.rename_project_button.invoke()
            assert app.project_tree.set(second, 'name') == 'Hồ sơ lưu'
            assert app.project.root.name == first
            with patch('project_ui.messagebox.askyesno', return_value=True):
                app.remove_project_button.invoke()
            assert app.project_tree.get_children() == (first,)
            assert second_folder.is_dir()
            assert app.project.root.name == first

            app.notebook.select(app.files_tab)
            app.update()
            assert app.setup_area.winfo_ismapped()
        finally:
            app.destroy()
