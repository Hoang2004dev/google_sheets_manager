import tkinter as tk
from pathlib import Path
from unittest.mock import patch
import pytest
import app as mod


def test_app_opens_projects_without_catalog_or_histories(tmp_path):
    history = tmp_path / 'upload_history.sqlite3'
    history.write_bytes(b'existing history')
    with patch.multiple(mod,DATA=tmp_path,CONFIG=tmp_path/'config.json',TOKEN=tmp_path/'token.json',LOG=tmp_path/'activity.log'):
        try: a=mod.App()
        except tk.TclError as e: pytest.skip(str(e))
        try:
            sid='abcdefghijklmnopqrstuv'; a.projects[sid]={'name':'Hiệp Hòa','link':'https://docs.google.com/spreadsheets/d/'+sid+'/edit','folder':'Excel'}
            a.refresh_project_combo(); a.activate_project(sid,False)
            assert Path(a.folder.get()).is_dir()
            assert [a.notebook.tab(tab, 'text') for tab in a.notebook.tabs()] == [
                'Đối chiếu', 'Dự án', 'Nhật ký',
            ]
            assert 'history' not in a.tree['columns']
            assert history.read_bytes() == b'existing history'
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


def test_workspace_switches_panes_without_losing_selection_or_sash(tmp_path):
    from core import Entry

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.geometry('800x560')
            app.entries = [Entry(tmp_path/'1-1.xlsx', [('Sheet1', '1-1')], status='Đã có')]
            app.apply_access('project', ('Dự án', {'1-1': {'sheetId': 5, 'title': '1-1'}}, True, 'OK'))
            app.render_files()
            app.tree.selection_set('0')
            app.remote_tree.selection_set('5')
            app.update()
            assert app.files_pane.winfo_ismapped() and app.sheets_pane.winfo_ismapped()
            app.workspace.sash_place(0, 460, 0)
            app.update()
            sash = app.workspace.sash_coord(0)[0]
            assert app.sheet_names_button.winfo_width() >= app.sheet_names_button.winfo_reqwidth()

            app.choose_workspace_view('files')
            app.update()
            assert app.files_pane.winfo_ismapped() and not app.sheets_pane.winfo_ismapped()
            app.choose_workspace_view('both')
            app.update()
            assert abs(app.workspace.sash_coord(0)[0] - sash) <= 1

            app.manage_toggle.invoke()
            app.mode.set('Áp dụng form mẫu')
            app.update()
            assert app.manage_panel.winfo_ismapped() and not app.files_pane.winfo_ismapped()
            _, top, _, height = app.remote_tree.bbox('5')
            assert top + height <= app.remote_tree.winfo_height()

            app.manage_toggle.invoke()
            app.update()
            assert app.files_pane.winfo_ismapped() and app.sheets_pane.winfo_ismapped()
            assert app.tree.selection() == ('0',)
            assert app.remote_tree.selection() == ('5',)
            assert abs(app.workspace.sash_coord(0)[0] - sash) <= 1
        finally:
            app.destroy()


def test_form_column_settings_apply_to_jobs_and_persist(tmp_path):
    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.apply_access('project', ('Dự án', {'1-1': {'sheetId': 5, 'title': '1-1'}}, True, 'OK'))
            job = app.new_job()
            assert (job['options']['delete_from'], job['options']['hide_from']) == ('K', 'H')
            assert 'XÓA cột từ K' in app.manage_confirmation(job)
            assert 'Ẩn các cột còn lại từ H' in app.manage_confirmation(job)
            app.form_delete_from.set(' aa ')
            app.form_hide_from.set('')
            job = app.new_job()
            assert (job['options']['delete_from'], job['options']['hide_from']) == ('AA', '')
            app.save_config()
        finally:
            app.destroy()

        restored = mod.App()
        try:
            assert restored.form_delete_from.get() == 'AA'
            assert restored.form_hide_from.get() == ''
        finally:
            restored.destroy()


def test_clear_column_job_uses_start_cell_and_checkbox(tmp_path):
    from tkinter import ttk

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.apply_access('project', ('Dự án', {'1-1': {'sheetId': 5, 'title': '1-1'}}, True, 'OK'))
            app.update()
            app.manage_toggle.invoke()
            app.mode.set('Xóa nội dung cột')
            app.update()
            job = app.new_job()
            assert job['mode'] == 'clear'
            assert job['options']['cell'] == 'G5'
            assert not job['options']['keep_khuyet']

            panel = next(frame for frame, modes in app.manage_options if 'Xóa nội dung cột' in modes)
            assert panel.winfo_ismapped()
            entry = next(widget for widget in panel.winfo_children() if isinstance(widget, ttk.Entry))
            button = next(widget for widget in panel.winfo_children() if isinstance(widget, ttk.Checkbutton))
            entry.delete(0, 'end')
            entry.insert(0, '$aa$9')
            button.invoke()
            with patch.object(app, 'run_manage') as run, patch.object(mod.messagebox, 'askyesno', return_value=True) as confirm:
                app.start_manage(preview=False)
                job, preview = run.call_args.args
                assert not preview
                assert job['options']['cell'] == 'AA9' and job['options']['keep_khuyet']
                assert 'từ AA9 trở xuống' in confirm.call_args.args[1]
                assert 'Giữ các ô bắt đầu bằng “khuyết”' in confirm.call_args.args[1]
        finally:
            app.destroy()


def test_audit_mode_default_checks_custom_cells_and_switching(tmp_path):
    from tkinter import ttk

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.apply_access('project', ('Dự án', {'1-1': {'sheetId': 5, 'title': '1-1'}}, True, 'OK'))
            app.manage_toggle.invoke()
            app.mode.set(mod.AUDIT_CHECK)
            app.update()
            frame = next(f for f, modes in app.manage_options if app.mode.get() in modes)
            assert frame.winfo_ismapped()
            job = app.new_job()
            assert job['mode'] == 'audit'
            checks = job['options']['checks']
            assert checks['symbols'] == {'cell': 'B5'}
            assert checks['dates'] == {'cell': 'C5'}
            assert checks['folios'] == {'cell': 'F5'}
            assert checks['attachment_codes'] == {'cell': 'H5', 'highlight_blanks': False}
            assert 'authors' not in checks and 'duplicates' not in checks

            app.attachment_cell.set('$aa$9')
            app.highlight_blank_codes.set(True)
            app.folio_cell.set('$ab$10')
            job = app.new_job()
            assert job['options']['checks']['attachment_codes'] == {'cell': 'AA9', 'highlight_blanks': True}
            assert job['options']['checks']['folios'] == {'cell': 'AB10'}
            note = app.manage_confirmation(job)
            assert 'từ AA9' in note and 'tô đỏ ô trống' in note and 'từ AB10' in note

            app.mode.set('Xóa nội dung cột')
            app.update()
            assert not frame.winfo_ismapped()
            assert 'checks' not in app.new_job()['options']
        finally:
            app.destroy()


def test_audit_export_excel_works_with_read_only_access(tmp_path):
    from tkinter import ttk

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.apply_access('project', ('Dự án', {'1': {'sheetId': 9, 'title': '1'}}, False, 'Chỉ đọc'))
            app.update_buttons()
            app.manage_toggle.invoke()
            app.mode.set(mod.AUDIT_CHECK)
            app.update()
            frame = next(f for f, modes in app.manage_options if app.mode.get() in modes)
            export = next(w for row in frame.winfo_children() for w in row.winfo_children()
                          if isinstance(w, ttk.Button) and w.cget('text') == 'Xuất lỗi Excel…')
            assert not export.instate(['disabled'])
            dest = str(tmp_path / 'audit.xlsx')
            with patch.object(mod.filedialog, 'asksaveasfilename', return_value=dest), \
                    patch.object(app, 'run_manage') as run:
                export.invoke()
            job, = run.call_args.args
            assert job['ids'] == [9] and job['mode'] == 'audit'
            assert run.call_args.kwargs == {'preview': True, 'report_path': dest}
        finally:
            app.destroy()


def test_audit_validation_for_authors_duplicates_and_empty_selection(tmp_path):
    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.apply_access('project', ('Hồ sơ', {'1': {'sheetId': 5, 'title': '1'}}, True, 'OK'))
            app.manage_toggle.invoke()
            app.mode.set(mod.AUDIT_CHECK)
            app.update()

            app.check_authors.set(True)
            with pytest.raises(ValueError, match='cụm từ'):
                app.new_job()
            app.author_phrase.set('Trung Dũng')
            assert app.new_job()['options']['checks']['authors'] == {'cell': 'E5', 'phrase': 'Trung Dũng'}

            app.check_duplicates.set(True)
            app.duplicate_right.set('b')
            with pytest.raises(ValueError, match='hai cột'):
                app.new_job()
            app.duplicate_right.set('aa')
            app.duplicate_first_row.set('0')
            with pytest.raises(ValueError, match='Hàng bắt đầu'):
                app.new_job()
            app.duplicate_first_row.set('8')
            assert app.new_job()['options']['checks']['duplicates'] == {'columns': ['B', 'AA'], 'first_row': 8}

            for var in (app.check_symbols, app.check_dates, app.check_folios,
                        app.check_attachments, app.check_authors, app.check_duplicates):
                var.set(False)
            with pytest.raises(ValueError, match='ít nhất một mục'):
                app.new_job()
        finally:
            app.destroy()


def test_audit_execute_prompts_for_report_path_and_runs_write(tmp_path):
    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.apply_access('project', ('Hồ sơ', {'1': {'sheetId': 7, 'title': '1'}}, True, 'OK'))
            app.update_buttons()
            app.manage_toggle.invoke()
            app.mode.set(mod.AUDIT_CHECK)
            app.update()
            dest = str(tmp_path / 'tong_quat.xlsx')
            with patch.object(mod.messagebox, 'askyesno', return_value=True), \
                    patch.object(mod.filedialog, 'asksaveasfilename', return_value=dest), \
                    patch.object(app, 'run_manage') as run:
                app.start_manage(False)
            job, preview = run.call_args.args
            assert job['mode'] == 'audit' and preview is False
            assert run.call_args.kwargs == {'report_path': dest}
        finally:
            app.destroy()


def test_connection_dialog_applies_link_on_connect(tmp_path):
    from tkinter import ttk

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            app.update()
            app.show_sheet_connection()
            dialog = next(widget for widget in app.winfo_children() if isinstance(widget, tk.Toplevel))
            panel, = dialog.winfo_children()
            entry = next(widget for widget in panel.winfo_children() if isinstance(widget, ttk.Entry))
            entry.insert(0, 'https://docs.google.com/spreadsheets/d/test-project-123/edit')
            assert not app.link.get()
            actions = next(widget for widget in panel.winfo_children() if isinstance(widget, ttk.Frame))
            connect = next(button for button in actions.winfo_children() if button.cget('text') == 'Kết nối')
            with patch.object(app, 'check_access') as check_access:
                connect.invoke()
            check_access.assert_called_once_with()
            assert app.link.get() == 'https://docs.google.com/spreadsheets/d/test-project-123/edit'
            assert not dialog.winfo_exists()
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
                    save.assert_not_called()
                    assert app.entries[0].status == 'Chưa có'
                    assert app.remote_tree.selection() == ('5',)
                    assert app.remote_tree.set('5', 'name') == '1-2'
        finally:
            app.destroy()


def test_ctrl_c_copies_selected_sheet_names_in_table_order(tmp_path):
    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            tabs = {
                '1-3': {'sheetId': 30, 'title': '1-3', 'index': 2},
                '1-1': {'sheetId': 10, 'title': '1-1', 'index': 0},
                '1-2': {'sheetId': 20, 'title': '1-2', 'index': 1},
            }
            app.apply_access('project', ('Dự án', tabs, False, 'Chỉ xem'))
            app.update()
            tree = app.remote_tree
            tree.focus_force()
            app.update()
            with patch.object(app, 'clipboard_clear') as clear, patch.object(app, 'clipboard_append') as copy:
                tree.event_generate('<Control-c>')
                clear.assert_not_called()
                copy.assert_not_called()

                tree.selection_set('30')
                tree.event_generate('<Control-c>')
                clear.assert_called_once_with()
                copy.assert_called_once_with('1-3\nTổng: 1 file')

                tree.selection_set('30', '10')
                tree.event_generate('<Control-c>')
                assert clear.call_count == 2
                assert copy.call_count == 2
                copy.assert_called_with('1-1, 1-3\nTổng: 2 file')
        finally:
            app.destroy()


def test_list_all_sheet_names_uses_fresh_metadata_and_both_output_formats(tmp_path):
    from types import SimpleNamespace
    from unittest.mock import Mock

    with patch.multiple(mod, DATA=tmp_path, CONFIG=tmp_path/'config.json',
                        TOKEN=tmp_path/'token.json', LOG=tmp_path/'activity.log'):
        try:
            app = mod.App()
        except tk.TclError as exc:
            pytest.skip(str(exc))
        try:
            sid = 'abcdefghijklmnopqrstuv'
            app.link.set(sid)
            titles = [f'1-{i}' for i in range(1, 480)] + ['Hồ sơ ẩn']
            tabs = {title: dict(sheetId=i, index=i, title=title, hidden=i == 479)
                    for i, title in reversed(list(enumerate(titles)))}
            metadata = Mock(return_value=('Trang tính A', tabs))
            app.service = SimpleNamespace(metadata=metadata)
            app.geometry('800x560')
            app.apply_access(sid, ('Trang tính A', {'cũ': {'sheetId': 502, 'title': 'cũ'}}, False, 'Chỉ xem'))
            app.remote_query.set('không khớp')
            app.show_workspace('both')
            app.update_buttons()
            app.update()
            assert app.remote_tree.get_children() == ()
            assert app.remote_tree.exists('502')
            assert app.sheet_names_button.winfo_ismapped()
            assert app.sheet_names_button.winfo_width() >= app.sheet_names_button.winfo_reqwidth()
            assert app.sheet_names_button.instate(['!disabled'])
            with patch.object(app, 'launch', side_effect=lambda work, done, *_: done(work())):
                app.sheet_names_button.invoke()
            metadata.assert_called_once_with(sid)

            dialog = next(widget for widget in app.winfo_children() if isinstance(widget, tk.Toplevel))
            frame, = dialog.winfo_children()
            options, body, actions, _ = frame.winfo_children()
            preview = next(widget for widget in body.winfo_children() if isinstance(widget, tk.Text))
            formats = {button.cget('text'): button for button in options.winfo_children()}
            buttons = {button.cget('text'): button for button in actions.winfo_children()}
            one_line = ', '.join(titles) + '\nTổng 480 file'
            per_row = '\n'.join(titles) + '\nTổng 480 file'
            assert preview.get('1.0', 'end-1c') == one_line
            assert preview.cget('state') == 'disabled'
            with patch.object(app, 'clipboard_clear') as clear, patch.object(app, 'clipboard_append') as copy:
                buttons['Sao chép'].invoke()
                clear.assert_called_once()
                copy.assert_called_once_with(one_line)
                formats['Liệt kê theo hàng'].invoke()
                assert preview.get('1.0', 'end-1c') == per_row
                destination = tmp_path / 'ten_tab.txt'
                with patch('app.filedialog.asksaveasfilename', return_value=str(destination)) as save:
                    buttons['Xuất TXT…'].invoke()
                assert save.call_args.kwargs['defaultextension'] == '.txt'
                assert destination.read_bytes() == per_row.encode('utf-8')
                copy.assert_called_once()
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
            assert not app.workspace.winfo_ismapped()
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

            app.show_workspace()
            app.update()
            assert app.workspace.winfo_ismapped()
        finally:
            app.destroy()
