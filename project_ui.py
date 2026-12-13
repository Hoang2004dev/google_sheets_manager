"""Project interface: no extra cloud sheets, no automatic mass renaming."""
import json
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog, colorchooser
from datetime import datetime
from pathlib import Path
from core import spreadsheet_id
from platform_support import open_directory
from sheet_ops import record_name, parse_cell, props
from project_tools import (ProjectState, save_json, load_json, read_catalog, clean_name,
    plan_renames, count_rows, sequence_request, range_tabs, read_rows, code)


AUTO_SYNC_MS = 60000


class ProjectUI:
    def init_projects(self, data, cfg):
        self.project_root = data / 'projects'
        self.project_root.mkdir(exist_ok=True)
        self.project_file = data / 'projects.json'
        self.projects = load_json(self.project_file, {})
        self.project = None
        self.project_name = tk.StringVar()
        self.catalog_version = tk.StringVar(value='01')
        self.catalog_target = tk.StringVar(value='01')
        self.catalog_search = tk.StringVar()
        self.catalog_filter = tk.StringVar(value='Tất cả')
        self.catalog_summary = tk.StringVar(value='Chưa có danh mục')
        self.auto_sync = tk.BooleanVar(value=True)
        self.project_setting = False
        self.start_project = None
        try:
            sid = spreadsheet_id(self.link.get())
        except ValueError:
            return
        if 'project' in cfg and cfg['project'] != sid:
            return
        if sid not in self.projects:
            self.projects[sid] = {'name': sid[:12], 'link': self.link.get(), 'folder': 'Excel'}
            project = ProjectState(self.project_root, sid)
            project.data.setdefault('prefs', {
                'folder_path': cfg.get('folder', ''),
                'recursive': self.recursive.get(),
                'all_tabs': self.all_tabs.get(),
            })
            project.save()
            save_json(self.project_file, self.projects)
        self.start_project = sid

    def project_bar(self, parent):
        self.project_combo = ttk.Combobox(parent, textvariable=self.project_name, state='readonly',
                                          width=6, font=self.text_font)
        self.controls.append(self.project_combo)
        self.project_combo.bind('<<ComboboxSelected>>', self.select_project)
        self.btn(parent, 'Dự án…', lambda: self.notebook.select(self.project_tab), side='right', locked=False)
        self.project_combo.pack(side='left', padx=(6, 0), fill='x', expand=True)
        self.refresh_project_combo()

    def make_project_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        actions = ttk.Frame(parent)
        actions.grid(row=0, column=0, sticky='ew', pady=(0, 6))
        self.btn(actions, 'Thêm dự án…', self.add_project, accent=True)
        self.activate_project_button = self.btn(actions, 'Dùng dự án', self.use_selected_project)
        self.rename_project_button = self.btn(actions, 'Đổi tên…', self.rename_project)
        self.remove_project_button = self.btn(actions, 'Bỏ liên kết…', self.remove_project, side='right')

        self.project_tree = self.table(parent, 1, [
            ('name', 'Tên dự án', 240), ('identifier', 'ID bảng tính', 330), ('state', 'Trạng thái', 120),
        ], selectmode='browse')
        self.project_tree.bind('<<TreeviewSelect>>', lambda _: self.update_project_buttons())
        self.project_tree.bind('<Double-1>', self.open_project_row)
        self.project_tree.bind('<Return>', lambda _: self.use_selected_project())
        self.empty_projects = ttk.Label(self.project_tree, style='Muted.TLabel', padding=6,
                                        text='Chưa có dự án. Bấm Thêm dự án… để bắt đầu.')

        details = ttk.Frame(parent)
        details.grid(row=2, column=0, sticky='ew', pady=(8, 0))
        details.columnconfigure((0, 1), weight=1, uniform='project')
        sheet = ttk.Frame(details, style='Card.TFrame', padding=(10, 7))
        sheet.grid(row=0, column=0, sticky='nsew', padx=(0, 4))
        folder = ttk.Frame(details, style='Card.TFrame', padding=(10, 7))
        folder.grid(row=0, column=1, sticky='nsew', padx=(4, 0))
        for panel in (sheet, folder):
            panel.columnconfigure(0, weight=1)

        ttk.Label(sheet, text='Dự án đang dùng', style='Section.TLabel').grid(row=0, column=0, sticky='w')
        ttk.Label(sheet, textvariable=self.project_name, width=1).grid(row=1, column=0, sticky='ew')
        link = ttk.Entry(sheet, textvariable=self.link, state='readonly', width=12, font=self.text_font)
        link.grid(row=2, column=0, sticky='ew', pady=(3, 2))
        sheet_actions = ttk.Frame(sheet)
        sheet_actions.grid(row=3, column=0, sticky='ew')
        self.sync_project_button = self.btn(sheet_actions, 'Đồng bộ', self.sync_project, accent=True)
        self.open_project_button = self.btn(sheet_actions, 'Mở trang tính', self.open_sheet)
        self.auto_sync_check = ttk.Checkbutton(sheet, text='Tự đồng bộ mỗi 60 giây', variable=self.auto_sync,
                                               command=self.save_config)
        self.auto_sync_check.grid(row=4, column=0, sticky='w', pady=(3, 0))
        self.controls.append(self.auto_sync_check)
        ttk.Label(sheet, textvariable=self.access_status, style='Muted.TLabel', width=1).grid(
            row=5, column=0, sticky='ew', pady=(3, 0))

        ttk.Label(folder, text='Thư mục Excel', style='Section.TLabel').grid(row=0, column=0, sticky='w')
        path = ttk.Entry(folder, textvariable=self.folder, state='readonly', width=12, font=self.text_font)
        path.grid(row=1, column=0, sticky='ew', pady=(4, 2))
        folder_actions = ttk.Frame(folder)
        folder_actions.grid(row=2, column=0, sticky='ew')
        self.folder_bar(folder_actions)
        self.backup_button, self.backup_menu = self.action_menu(folder_actions, 'Sao lưu…')
        self.backup_menu.add_command(label='Tải bản sao XLSX', command=self.backup_project)
        self.backup_menu.add_command(label='Mở thư mục sao lưu', command=self.open_backup_folder)
        self.refresh_project_table()

    def update_project_buttons(self):
        active = self.project.root.name if self.project else None
        selected = self.selected_project_sid()
        ready = active is not None and not self.busy
        can_edit_list = selected is not None and not self.busy
        for control, enabled in (
            (self.activate_project_button, can_edit_list and selected != active),
            (self.rename_project_button, can_edit_list),
            (self.remove_project_button, can_edit_list),
            (self.sync_project_button, ready and self.service),
            (self.open_project_button, ready),
            (self.auto_sync_check, ready),
            (self.backup_button, ready),
            (self.project_folder_button, ready),
        ):
            control.state(['!disabled' if enabled else 'disabled'])
        self.backup_menu.entryconfigure('Tải bản sao XLSX', state='normal' if ready and self.service else 'disabled')
        state = 'normal' if self.editable else 'disabled'
        for label in ('Xóa chữ thừa / chuẩn hóa tên', 'Tô màu', 'Xóa màu', 'Đánh lại STT'):
            self.utility_menu.entryconfigure(label, state=state)

    def refresh_project_combo(self):
        self.project_combo['values'] = [f'{p["name"]} [{sid[:8]}]' for sid, p in self.projects.items()]
        if hasattr(self, 'project_tree'):
            self.refresh_project_table()

    def refresh_project_table(self, select=None):
        active = self.project.root.name if self.project else None
        rows = {sid: ((info['name'], sid, 'Đang dùng' if sid == active else ''), ())
                for sid, info in self.projects.items()}
        table = self.table_rows[self.project_tree]
        table.replace(rows)
        table.show(rows)
        if select in rows:
            self.project_tree.selection_set(select)
            self.project_tree.focus(select)
        if rows:
            self.empty_projects.place_forget()
        else:
            self.empty_projects.place(relx=0.5, rely=0.56, anchor='center')
        self.update_project_buttons()

    def selected_project_sid(self):
        selection = self.project_tree.selection()
        return selection[0] if selection and selection[0] in self.projects else None

    def select_project(self, event=None):
        index = self.project_combo.current()
        if index >= 0:
            sid = list(self.projects)[index]
            if not self.project or self.project.root.name != sid:
                self.activate_project(sid)

    def open_project_row(self, event):
        sid = self.project_tree.identify_row(event.y)
        if sid in self.projects:
            self.project_tree.selection_set(sid)
            self.use_selected_project()

    def use_selected_project(self):
        sid = self.selected_project_sid()
        if sid and not self.busy and (not self.project or self.project.root.name != sid):
            self.activate_project(sid)

    def rename_project(self):
        sid = self.selected_project_sid()
        if not sid or self.busy:
            return
        info = self.projects[sid]
        name = simpledialog.askstring('Đổi tên dự án', 'Tên mới:', initialvalue=info['name'], parent=self)
        if not name or not name.strip():
            return
        info['name'] = name.strip()
        save_json(self.project_file, self.projects)
        if self.project and self.project.root.name == sid:
            self.project_name.set(f'{info["name"]} [{sid[:8]}]')
        self.refresh_project_combo()

    def add_project(self):
        if self.busy:
            return
        link = simpledialog.askstring('Dự án', 'Link hoặc ID Google Sheets:', initialvalue=self.link.get(), parent=self)
        if not link:
            return
        try:
            sid = spreadsheet_id(link)
        except ValueError as exc:
            messagebox.showerror('Dự án', str(exc), parent=self)
            return
        name = simpledialog.askstring('Dự án', 'Tên dễ nhớ:',
                                      initialvalue=self.projects.get(sid, {}).get('name', ''), parent=self)
        if not name or not name.strip():
            return
        existing_id = None
        try:
            existing_id = spreadsheet_id(self.link.get())
        except ValueError:
            pass
        if sid not in self.projects and sid == existing_id and self.folder.get().strip():
            project = ProjectState(self.project_root, sid)
            project.data.setdefault('prefs', {
                'folder_path': self.folder.get(),
                'recursive': self.recursive.get(),
                'all_tabs': self.all_tabs.get(),
            })
            project.save()
        project = self.projects.setdefault(sid, {'folder': 'Excel'})
        project.update(name=name.strip(), link=f'https://docs.google.com/spreadsheets/d/{sid}/edit')
        save_json(self.project_file, self.projects)
        self.refresh_project_combo()
        self.activate_project(sid)

    def remove_project(self):
        sid = self.selected_project_sid()
        if not sid or self.busy:
            return
        name = self.projects[sid]['name']
        if not messagebox.askyesno('Bỏ liên kết', f'Bỏ dự án {name} khỏi danh sách? Dữ liệu trên Google và lịch sử cục bộ vẫn được giữ.', parent=self):
            return
        active = self.project is not None and self.project.root.name == sid
        if active:
            self.save_project_prefs()
        del self.projects[sid]
        save_json(self.project_file, self.projects)
        if active:
            self.detach_project()
            self.link.set('')
            self.folder.set('')
            self.save_config()
        self.refresh_project_combo()

    def detach_project(self):
        self.project = None
        self.project_name.set('')
        self.stats.set('Chưa đếm dòng')
        self.remote = {}
        self.entries = []
        self.selected.clear()
        self.sid = None
        self.editable = False
        self.scan_state = None
        self.local_scan = None
        self.refresh_project_table()
        self.render_remote()
        self.reclassify(False)

    def link_changed(self, *_):
        if self.project_setting:
            return
        try:
            sid = spreadsheet_id(self.link.get())
        except ValueError:
            sid = None
        if self.project and self.project.root.name != sid:
            self.save_project_prefs()
            self.detach_project()
        elif self.sid and self.sid != sid:
            self.remote = {}
            self.sid = None
            self.render_remote()
            self.reclassify(False)
        self.invalidate()

    def activate_project(self, sid, refresh=True):
        if self.busy or sid not in self.projects:
            return
        self.save_project_prefs()
        self.project = ProjectState(self.project_root, sid)
        info = self.projects[sid]
        self.project_name.set(f'{info["name"]} [{sid[:8]}]')
        self.refresh_project_table(select=sid)
        self.project_setting = True
        try:
            self.link.set(info['link'])
        finally:
            self.project_setting = False
        self.remote = {}
        self.entries = []
        self.selected.clear()
        self.sid = None
        self.editable = False
        self.scan_state = None
        self.local_scan = None
        prefs = self.project.data.get('prefs', {})
        self.recursive.set(prefs.get('recursive', False))
        self.all_tabs.set(prefs.get('all_tabs', False))
        self.scope.set(prefs.get('scope', 'Tab hồ sơ dạng số'))
        self.auto_sync.set(prefs.get('auto_sync', True))
        self.refresh_folders()
        if prefs.get('folder_path'):
            self.folder.set(prefs['folder_path'])
        else:
            self.set_project_folder(info.get('folder', 'Excel'))
        self.stats.set('Chưa đếm dòng')
        self.catalog_version.set(self.project.data.get('version', '01'))
        self.catalog_target.set(self.project.data.get('target', '01'))
        self.update_catalog_versions()
        self.remote_query.set('')
        self.render_remote()
        self.reclassify(False)
        self.save_config()
        if refresh and self.service:
            if self.folder.get().strip() and Path(self.folder.get()).is_dir():
                self.refresh(show_files=self.notebook.select() != str(self.project_tab))
            else:
                self.sync_project()

    def save_project_prefs(self):
        if self.project:
            prefs = dict(recursive=self.recursive.get(), all_tabs=self.all_tabs.get(), scope=self.scope.get(),
                         auto_sync=self.auto_sync.get(), folder_path=self.folder.get())
            if prefs != self.project.data.get('prefs'):
                self.project.data['prefs'] = prefs
                self.project.save()

    def folder_bar(self, parent):
        self.project_folder_button, menu = self.action_menu(parent, 'Thư mục dự án…')
        self.folder_menu = tk.Menu(menu, tearoff=False)
        menu.add_cascade(label='Chọn thư mục dự án', menu=self.folder_menu)
        menu.add_command(label='Chọn thư mục khác…', command=self.choose_folder)
        menu.add_command(label='Tạo thư mục', command=self.new_project_folder)
        menu.add_command(label='Thêm tệp Excel', command=self.import_files)
        menu.add_command(label='Mở thư mục đang chọn', command=self.open_folder)

    def refresh_folders(self):
        if not self.project:
            return
        root = self.project.root / 'files'
        (root / 'Excel').mkdir(parents=True, exist_ok=True)
        self.folder_menu.delete(0, 'end')
        for name in sorted(p.name for p in root.iterdir() if p.is_dir()):
            self.folder_menu.add_command(label=name, command=lambda folder=name: self.set_project_folder(folder))

    def set_project_folder(self, name):
        if not self.project:
            return
        if not name or name in ('.', '..') or Path(name).name != name or '/' in name or '\\' in name:
            name = 'Excel'
        path = self.project.root / 'files' / name
        path.mkdir(parents=True, exist_ok=True)
        self.folder.set(str(path))
        self.projects[self.project.root.name]['folder'] = name
        save_json(self.project_file, self.projects)
        self.entries = []
        self.local_scan = None
        self.selected.clear()
        self.reclassify(False)
        self.save_config()

    def new_project_folder(self):
        if not self.project: messagebox.showinfo('Thư mục','Thêm dự án trước.'); return
        name=simpledialog.askstring('Thư mục','Tên thư mục mới:',parent=self)
        if not name: return
        name=name.strip()
        if not name or name in ('.','..') or any(c in name for c in '<>:"/\\|?*') or name.endswith('.'):
            messagebox.showerror('Thư mục','Tên không hợp lệ.'); return
        try: self.set_project_folder(name); self.refresh_folders()
        except OSError as e: messagebox.showerror('Thư mục',str(e))

    def import_files(self):
        if not self.project: messagebox.showinfo('Excel','Thêm dự án trước.'); return
        if not self.folder.get().strip() or not Path(self.folder.get()).is_dir():
            messagebox.showerror('Excel', 'Hãy chọn thư mục Excel hợp lệ.', parent=self)
            return
        paths = filedialog.askopenfilenames(parent=self, filetypes=[('Excel', '*.xlsx *.xlsm *.xls')])
        folder = Path(self.folder.get())
        copied=0
        try:
            for source in map(Path,paths):
                dest=folder/source.name
                if dest.exists():
                    if source.resolve()==dest.resolve(): continue
                    if not messagebox.askyesno('Trùng file',f'Ghi đè {dest.name} trong thư mục dự án?'): continue
                shutil.copy2(source,dest); copied+=1
            if copied: self.refresh(show_files=False)
        except OSError as e: messagebox.showerror('Excel',str(e))

    def open_folder(self):
        if not self.folder.get().strip() or not Path(self.folder.get()).is_dir():
            messagebox.showerror('Thư mục Excel', 'Hãy chọn thư mục Excel hợp lệ.', parent=self)
            return
        try:
            open_directory(Path(self.folder.get()).resolve())
        except OSError as exc:
            messagebox.showerror('Thư mục Excel', str(exc), parent=self)

    def sync_project(self, quiet=False):
        if self.busy or not self.service or not self.project:
            return
        sid = self.project.root.name
        service = self.service
        self.launch(lambda: service.access(sid), lambda access: self.accept_sync(sid, access),
                    'Đang đồng bộ Google Sheets…', quiet=quiet)

    def auto_project_sync(self):
        if self.auto_sync.get():
            self.sync_project(True)
        self.sync_timer = self.after(AUTO_SYNC_MS, self.auto_project_sync)

    def observe_project(self, sid, tabs):
        if self.project and self.project.root.name == sid:
            self.project.observe(tabs)

    def catalog_ui(self, notebook):
        frame = ttk.Frame(notebook, padding=9)
        notebook.add(frame, text='Danh mục / GUID')
        self.catalog_tab = frame
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(2, weight=1)

        filters = ttk.Frame(frame)
        filters.grid(row=0, column=0, sticky='ew')
        self.btn(filters, 'Nhập danh mục Excel', self.import_catalog, accent=True)
        for label, variable, name in (
            ('Đời mã đang dùng', self.catalog_version, 'version_combo'),
            ('Đời mã đích', self.catalog_target, 'target_combo'),
        ):
            ttk.Label(filters, text=label).pack(side='left', padx=(8, 3))
            combo = ttk.Combobox(filters, textvariable=variable, state='readonly', width=5, font=self.text_font)
            combo.pack(side='left')
            combo.bind('<<ComboboxSelected>>', self.catalog_changed)
            self.controls.append(combo)
            setattr(self, name, combo)
        _, actions = self.action_menu(filters, 'Thao tác…', side='right')
        for label, command in (
            ('Liên kết hồ sơ', self.bind_catalog), ('Khóa các khớp duy nhất', self.bind_unique),
            ('Đổi tên theo mã đích', self.rename_catalog), ('Đổi tên tự nhập', self.rename_catalog_custom),
            ('Hoàn tác tên', self.undo_catalog), ('Mở sheet', self.open_catalog_tab),
            ('Sao chép GUID', self.copy_guid), ('Xuất đối chiếu CSV', self.export_catalog),
            ('Sao chép mã còn thiếu', self.copy_missing),
        ):
            actions.add_command(label=label, command=command)

        search = ttk.Frame(frame)
        search.grid(row=1, column=0, sticky='ew', pady=(4, 6))
        ttk.Label(search, text='Tìm hồ sơ').pack(side='left', padx=(0, 6))
        search_entry = ttk.Entry(search, textvariable=self.catalog_search, width=12, font=self.text_font)
        search_entry.pack(side='left', fill='x', expand=True)
        search_entry.bind('<Return>', lambda _: self.filter_catalog())
        combo = ttk.Combobox(search, textvariable=self.catalog_filter, state='readonly',
                             values=('Tất cả', 'Có sheet', 'Thiếu', 'Cần kiểm tra'), width=14, font=self.text_font)
        combo.pack(side='left', padx=(6, 0))
        self.catalog_tree = self.table(frame, 2, [
            ('name', 'Sheet hiện tại', 135), ('guid', 'GUID', 260), ('gid', 'GID', 90),
            ('base', 'HS gốc', 85), ('old', 'Mã gốc 01', 105), ('current', 'Mã đời đang dùng', 145),
            ('new', 'Mã đích', 105), ('temp', 'Mã tạm', 105), ('title', 'Tiêu đề', 240),
            ('status', 'Trạng thái', 160), ('rows', 'Số dòng', 75),
        ], selectmode='browse')
        self.catalog_tree.bind('<Double-1>', lambda _: self.rename_catalog_custom())
        self.catalog_tree.bind('<F2>', lambda _: self.rename_catalog_custom())
        self.catalog_search.trace_add('write', lambda *_: self.schedule_search(self.catalog_tree, self.filter_catalog))
        self.catalog_filter.trace_add('write', lambda *_: self.filter_catalog())
        ttk.Label(frame, textvariable=self.catalog_summary, style='Muted.TLabel').grid(
            row=3, column=0, sticky='w', pady=(5, 0))

        hist = ttk.Frame(notebook, padding=9)
        notebook.add(hist, text='Lịch sử tên')
        self.project_history_tab = hist
        self.loaded_project_history = None
        hist.columnconfigure(0, weight=1)
        hist.rowconfigure(1, weight=1)
        self.btn(hist, 'Hoàn tác tên từ dòng lịch sử', self.undo_history, grid=(0, 0)).grid_configure(sticky='w')
        self.project_history_tree = self.table(hist, 1, [
            ('at', 'Thời gian', 180), ('act', 'Thao tác', 175), ('gid', 'GID', 100),
            ('before', 'Trước', 160), ('after', 'Sau', 160), ('detail', 'Chi tiết', 300),
        ], selectmode='browse')
        self.render_catalog()

    def update_catalog_versions(self):
        if not self.project: return
        versions=self.project.data['catalog'].get('versions',['01'])
        self.version_combo['values']=['all']+versions; self.target_combo['values']=versions
        if self.catalog_version.get() not in ['all']+versions: self.catalog_version.set('01')
        if self.catalog_target.get() not in versions: self.catalog_target.set(versions[-1])

    def catalog_changed(self,event=None):
        if self.project:
            self.project.data.update(version=self.catalog_version.get(),target=self.catalog_target.get()); self.project.save(); self.render_catalog()

    def import_catalog(self):
        if not self.project: messagebox.showinfo('Danh mục','Thêm dự án trước.'); return
        path=filedialog.askopenfilename(filetypes=[('Excel','*.xlsx *.xlsm')]);
        if not path: return
        project=self.project
        def work(): return read_catalog(Path(path))
        def done(catalog):
            if not messagebox.askyesno('Danh mục',f'{len(catalog["records"])} hồ sơ, đời {", ".join(catalog["versions"])}. Thay danh mục hiện tại? Liên kết GID cũ vẫn giữ theo mã 01.'): return
            stamp=datetime.now().strftime('%Y%m%d-%H%M%S-%f'); dest=project.root/'catalogs'/f'{stamp}{Path(path).suffix}'; dest.parent.mkdir(exist_ok=True); shutil.copy2(path,dest)
            project.data['catalog']=catalog; project.event('Nhập danh mục',detail=str(dest.name)); project.save(); self.catalog_version.set('all'); self.catalog_target.set(catalog['versions'][-1]); self.update_catalog_versions(); self.catalog_changed()
        self.launch(work,done,'Đang đọc danh mục…')

    def compare_catalog(self):
        if not self.project or self.sid!=self.project.root.name: return [],[],[]
        return self.project.compare(self.remote.values(),self.catalog_version.get())

    def render_catalog(self):
        if not hasattr(self, 'catalog_tree'):
            return
        self.catalog_dirty = True
        self.load_catalog_if_visible()
        self.render_project_history()

    def load_catalog_if_visible(self):
        if not self.catalog_dirty or self.notebook.select() != str(self.catalog_tab):
            return
        self.catalog_rows = {}
        self.catalog_index = {}
        items = {}
        if self.project:
            rows, missing, uncertain = self.compare_catalog()
            current_version = self.catalog_version.get()
            target = self.catalog_target.get()
            counts = self.project.data['counts']

            def add_row(iid, row, record, status):
                aliases = record.get('aliases', {})
                base = record.get('base', '')
                gid = row.get('gid', '')
                values = (row.get('name', ''), row.get('guid', ''), gid, base.split('-', 1)[-1],
                          base, aliases.get(current_version, '—'), aliases.get(target, ''),
                          record.get('temp', ''), record.get('title', ''), status, counts.get(gid, '—'))
                items[iid] = (values, ())
                self.catalog_rows[iid] = (row, record, status)
                self.catalog_index[iid] = ' '.join(map(str, values)).casefold()

            for row in rows:
                add_row('g' + row['gid'], row, row['record'] or {}, row['status'])
            for record in missing:
                add_row('m' + record['base'], {}, record, 'Thiếu')
            for record in uncertain:
                add_row('u' + record['base'], {}, record, 'Cần xác minh')

            if self.sid == self.project.root.name:
                known = [counts[row['gid']] for row in rows if row['gid'] in counts]
                records = self.project.data['catalog'].get('records', [])
                self.catalog_summary.set(f'{len(rows)} sheet | {len(missing)} thiếu | {len(uncertain)} cần xác minh | '
                                         f'{len(records)} hồ sơ | {sum(known)} dòng ({len(known)} sheet đã đếm)')
            else:
                self.catalog_summary.set('Chưa đồng bộ — chưa kết luận hồ sơ thiếu')
        else:
            self.catalog_summary.set('Chưa chọn dự án')
        self.table_rows[self.catalog_tree].replace(items)
        self.catalog_dirty = False
        self.filter_catalog()

    def filter_catalog(self):
        self.cancel_view(self.filter_catalog)
        if self.catalog_dirty:
            self.load_catalog_if_visible()
            return
        query = self.catalog_search.get().casefold().strip()
        mode = self.catalog_filter.get()
        checks = ('Mơ hồ', 'Trùng hồ sơ', 'Mất mã gốc', 'Ngoài danh mục', 'Cần xác minh')
        visible = []
        for iid, text in self.catalog_index.items():
            if query and query not in text:
                continue
            status = self.catalog_rows[iid][2]
            if (mode == 'Tất cả' or (mode == 'Có sheet' and iid.startswith('g'))
                    or (mode == 'Thiếu' and status == 'Thiếu') or (mode == 'Cần kiểm tra' and status in checks)):
                visible.append(iid)
        self.table_rows[self.catalog_tree].show(visible)

    def render_project_history(self):
        if self.notebook.select() != str(self.project_history_tab):
            return
        history = self.project.data['history'] if self.project else ()
        snapshot = (self.project, len(history))
        if snapshot == self.loaded_project_history:
            return
        table = self.table_rows[self.project_history_tree]
        if self.loaded_project_history is None or self.loaded_project_history[0] is not self.project:
            self.project_history_tree.selection_remove(self.project_history_tree.selection())
        rows = {str(i): ((event['at'], event['action'], event.get('gid') or '', event['before'],
                         event['after'], event['detail']), ())
                for i, event in reversed(list(enumerate(history)))}
        table.replace(rows)
        table.show(rows)
        self.loaded_project_history = snapshot

    def selected_catalog(self):
        if self.busy:
            raise ValueError('Chờ công việc hiện tại kết thúc.')
        s=self.catalog_tree.selection()
        if not s or s[0] not in self.catalog_rows: raise ValueError('Chọn một dòng có sheet.')
        row,rec,status=self.catalog_rows[s[0]]
        if not row.get('gid'): raise ValueError('Hồ sơ chưa có sheet.')
        return row,rec,status

    def bind_catalog(self):
        try:
            row,rec,status=self.selected_catalog(); base=simpledialog.askstring('Liên kết','Mã gốc đầy đủ (ví dụ 97-427). Để trống để bỏ liên kết:',initialvalue=rec.get('base',''),parent=self)
            if base is not None: self.project.bind(row['gid'],base.strip()); self.render_catalog()
        except Exception as e: messagebox.showerror('Liên kết',str(e))

    def bind_unique(self):
        if not self.project: return
        rows,_,_=self.compare_catalog(); candidates=[r for r in rows if r['status']=='Khớp tên (chưa khóa)']
        if not candidates: return
        if not messagebox.askyesno('Liên kết',f'Khóa {len(candidates)} liên kết theo đời mã {self.catalog_version.get()}? Chỉ làm khi bạn chắc đời mã đúng.'): return
        try:
            for row in candidates: self.project.bind(row['gid'],row['record']['base'])
        except Exception as e: messagebox.showerror('Liên kết',str(e))
        self.render_catalog()

    def rename_catalog(self):
        try:
            row,rec,status=self.selected_catalog()
            if status!='Đã liên kết': raise ValueError('Khóa liên kết hồ sơ trước khi đổi theo danh mục.')
            name=rec['aliases'].get(self.catalog_target.get())
            if not name: raise ValueError('Không có mã đích.')
            self.rename_changes({int(row['gid']):name})
        except Exception as e: messagebox.showerror('Đổi tên',str(e))

    def rename_catalog_custom(self):
        try:
            row,rec,status=self.selected_catalog()
            name=simpledialog.askstring('Đổi tên','Tên mới:',initialvalue=row['name'],parent=self)
            if name and name.strip()!=row['name']:
                if status=='Khớp tên (chưa khóa)':
                    if not messagebox.askyesno('Liên kết',f'Khóa hồ sơ {rec["base"]} trước khi đổi tên?'): return
                    self.project.bind(row['gid'],rec['base'])
                self.rename_changes({int(row['gid']):name.strip()})
        except Exception as e: messagebox.showerror('Đổi tên',str(e))

    def copy_guid(self):
        try:
            row,_,_=self.selected_catalog(); self.clipboard_clear(); self.clipboard_append(row['guid']); self.add_log('Đã sao chép GUID: '+row['guid'])
        except Exception as e: messagebox.showerror('GUID',str(e))

    def open_catalog_tab(self):
        try:
            import webbrowser
            row,_,_=self.selected_catalog(); webbrowser.open(f'https://docs.google.com/spreadsheets/d/{self.sid}/edit#gid={row["gid"]}')
        except Exception as e: messagebox.showerror('Mở sheet',str(e))

    def undo_catalog(self):
        try:
            row,_,_=self.selected_catalog(); self.undo_gid(row['gid'])
        except Exception as e: messagebox.showerror('Hoàn tác',str(e))

    def undo_gid(self,gid,event=None):
        if not self.project: return
        h=event or next((h for h in reversed(self.project.data['history']) if h['action']=='Đổi tên (đồng bộ)' and h['gid']==gid),None)
        if not h: raise ValueError('Không có lịch sử đổi tên.')
        p=next((p for p in self.remote.values() if str(p['sheetId'])==gid),None)
        if not p or p['title']!=h['after']: raise ValueError('Tên hiện tại không khớp lịch sử. Không tự ghi đè.')
        self.rename_changes({int(gid):h['before']})

    def undo_history(self):
        try:
            i=self.project_history_tree.selection()[0]; h=self.project.data['history'][int(i)]
            if h['action']!='Đổi tên (đồng bộ)': raise ValueError('Chọn dòng đổi tên.')
            self.undo_gid(h['gid'],h)
        except Exception as e: messagebox.showerror('Hoàn tác',str(e))

    def copy_missing(self):
        _,missing,_=self.compare_catalog(); target=self.catalog_target.get(); self.clipboard_clear(); self.clipboard_append('\n'.join(r['aliases'].get(target,r['base']) for r in missing)); messagebox.showinfo('Danh mục',f'Đã sao chép {len(missing)} mã thiếu.')

    def export_catalog(self):
        if not self.project: return
        import csv
        rows,missing,uncertain=self.compare_catalog(); path=filedialog.asksaveasfilename(defaultextension='.csv',initialfile='doi_chieu_danh_muc.csv',filetypes=[('CSV','*.csv')]);
        if not path: return
        versions=self.project.data['catalog'].get('versions',[])
        with open(path,'w',encoding='utf-8-sig',newline='') as f:
            w=csv.writer(f); w.writerow(['Sheet','GUID','GID','Mã gốc','Mã tạm','Tiêu đề','Trạng thái','Số dòng']+versions)
            def emit(row,rec,status): w.writerow([row.get('name',''),row.get('guid',''),row.get('gid',''),rec.get('base',''),rec.get('temp',''),rec.get('title',''),status,self.project.data['counts'].get(row.get('gid',''),'')]+[rec.get('aliases',{}).get(v,'') for v in versions])
            for row in rows: emit(row,row['record'] or {},row['status'])
            for rec in missing: emit({},rec,'Thiếu')
            for rec in uncertain: emit({},rec,'Cần xác minh')

    def rename_changes(self,changes):
        if self.busy or not self.sid or not self.service or not self.editable: raise ValueError('Cần đồng bộ và quyền chỉnh sửa.')
        old={p['sheetId']:p['title'] for p in self.remote.values()}; changes={i:n for i,n in changes.items() if n!=old.get(i)}
        if not changes: return
        plan_renames(list(self.remote.values()),changes)
        preview='\n'.join(f'{old[i]} → {n}' for i,n in list(changes.items())[:15])
        if not messagebox.askyesno('Đổi tên',f'{len(changes)} sheet\n{preview}'+('\n…' if len(changes)>15 else '')+'\nTiếp tục?'): return
        sid=self.sid; service=self.service; project=self.project
        if project:
            project.event('Yêu cầu đổi tên',detail=json.dumps({i:[old[i],n] for i,n in changes.items()},ensure_ascii=False)); project.save()
        def work():
            _,tabs,edit,reason=service.access(sid)
            if not edit: raise PermissionError(reason)
            now={p['sheetId']:p['title'] for p in tabs.values()}
            if any(now.get(i)!=old[i] for i in changes): raise ValueError('Sheet đã thay đổi bên ngoài. Đồng bộ lại.')
            req=plan_renames(list(tabs.values()),changes)
            service.write(service.sheets.spreadsheets().batchUpdate(spreadsheetId=sid,body={'requests':req})); return service.access(sid)
        self.launch(work,lambda a:(self.apply_access(sid,a),self.reclassify(True)),'Đang đổi tên…')

    def utility_bar(self, parent):
        button, self.utility_menu = self.action_menu(parent, 'Công cụ…', side='right')
        self.read_controls.append(button)
        for label, command in (
            ('Xóa chữ thừa / chuẩn hóa tên', self.clean_tabs),
            ('Tô màu', lambda: self.paint_tabs(False)), ('Xóa màu', lambda: self.paint_tabs(True)),
            ('Đánh lại STT', self.renumber_tabs), ('Đếm dòng', self.count_tabs),
            ('Đếm từ… đến…', lambda: self.count_tabs(True)),
        ):
            self.utility_menu.add_command(label=label, command=command)

    def scoped_tabs(self):
        if not self.sid or not self.service: raise ValueError('Đồng bộ dự án trước.')
        scope=self.scope.get(); selected=set(self.remote_tree.selection()); tabs=list(self.remote.values())
        if scope=='Tab đã chọn': tabs=[p for p in tabs if str(p['sheetId']) in selected]
        elif scope=='Tab hồ sơ dạng số': tabs=[p for p in tabs if record_name(p['title'])]
        tabs=[p for p in tabs if p.get('sheetType','GRID')=='GRID']
        if not tabs: raise ValueError('Không có sheet phù hợp phạm vi.')
        return tabs

    def clean_tabs(self):
        try:
            tabs=self.scoped_tabs(); remove=simpledialog.askstring('Chuẩn hóa tên','Chuỗi cần xóa (ví dụ Bản sao của ). Để trống nếu chỉ chuẩn hóa. Với tên có tiền tố, chọn phạm vi Tất cả tab hoặc Tab đã chọn trước:',parent=self)
            if remove is None: return
            self.rename_changes({p['sheetId']:clean_name(p['title'],remove) for p in tabs})
        except Exception as e: messagebox.showerror('Tên',str(e))

    def validate_scope(self,service,sid,tabs,write=False):
        _,fresh,edit,reason=service.access(sid)
        if write and not edit: raise PermissionError(reason)
        current={p['sheetId']:p for p in fresh.values()}
        if any(p['sheetId'] not in current or current[p['sheetId']]['title']!=p['title'] for p in tabs): raise ValueError('Sheet thay đổi, đồng bộ lại.')
        return [current[p['sheetId']] for p in tabs]

    def paint_tabs(self,clear):
        try:
            tabs=self.scoped_tabs()
            if not self.editable: raise PermissionError('Cần quyền chỉnh sửa.')
            color=None if clear else colorchooser.askcolor(parent=self)[0]
            if not clear and color is None: return
            if not messagebox.askyesno('Màu tab',f'{"Xóa màu" if clear else "Tô màu"} {len(tabs)} sheet theo phạm vi đang chọn?'): return
            sid=self.sid; service=self.service; project=self.project
            def work():
                fresh=self.validate_scope(service,sid,tabs,True)
                req=[props(p['sheetId'],'tabColorStyle,tabColor') if clear else props(p['sheetId'],'tabColorStyle',tabColorStyle={'rgbColor':dict(zip(('red','green','blue'),[v/255 for v in color]))}) for p in fresh]
                service.write(service.sheets.spreadsheets().batchUpdate(spreadsheetId=sid,body={'requests':req})); return service.access(sid)
            def done(a):
                if project: project.event('Xóa màu' if clear else 'Tô màu',detail=f'{len(tabs)} sheet'); project.save()
                self.apply_access(sid,a); self.reclassify(True)
            self.launch(work,done,'Đang cập nhật màu…')
        except Exception as e: messagebox.showerror('Màu',str(e))

    def count_tabs(self,ranged=False):
        try:
            tabs=[] if ranged else self.scoped_tabs()
            if ranged:
                if not self.sid or not self.service: raise ValueError('Đồng bộ dự án trước.')
                tabs=[p for p in self.remote.values() if record_name(p['title']) and p.get('sheetType','GRID')=='GRID']
                a=simpledialog.askstring('Đếm dòng','Tên hồ sơ bắt đầu:',parent=self)
                if a is None: return
                b=simpledialog.askstring('Đếm dòng','Tên hồ sơ kết thúc:',parent=self)
                if b is None: return
                tabs=range_tabs(tabs,a.strip(),b.strip())
            sid=self.sid; service=self.service; project=self.project
            def work():
                fresh=self.validate_scope(service,sid,tabs); result={}
                for i,(p,rows) in enumerate(read_rows(service,sid,fresh),1):
                    if self.stop.is_set(): raise RuntimeError('Đã dừng, chưa lưu thống kê.')
                    result[str(p['sheetId'])]=count_rows(rows); self.events.put(('progress',(i,len(tabs),p['title'])))
                return result
            def done(result):
                if project: project.data['counts'].update(result); project.data.setdefault('count_at',{}).update({gid:datetime.now().isoformat(timespec='seconds') for gid in result}); project.event('Đếm dòng',detail=f'{len(result)} sheet, {sum(result.values())} dòng'); project.save()
                self.stats.set(f'{len(result)} sheet | Tổng: {sum(result.values()):,} dòng (từ hàng 5)'); self.render_remote(); messagebox.showinfo('Thống kê',self.stats.get())
            self.launch(work,done,'Đang đếm dòng…',upload=True)
        except Exception as e: messagebox.showerror('Đếm',str(e))

    def renumber_tabs(self):
        try:
            tabs=self.scoped_tabs()
            if not self.editable: raise PermissionError('Cần quyền chỉnh sửa.')
            start=simpledialog.askstring('STT','Ô bắt đầu (A5 mặc định):',initialvalue='A5',parent=self)
            if start is None: return
            parse_cell(start)
            if not messagebox.askyesno('STT',f'Ghi đè cột STT từ {start} đến dòng có dữ liệu cuối cùng (bỏ qua cột STT khi xác định cuối) trên {len(tabs)} sheet?'): return
            sid=self.sid; service=self.service; project=self.project
            def work():
                fresh=self.validate_scope(service,sid,tabs,True); req=[]
                for p,rows in read_rows(service,sid,fresh):
                    if self.stop.is_set(): raise RuntimeError('Đã dừng trước khi ghi.')
                    r=sequence_request(p,rows,start)
                    if r: req.append(r)
                if self.stop.is_set(): raise RuntimeError('Đã dừng trước khi ghi.')
                # Keep each API payload modest; report completed batches if a later write fails.
                completed=0; batch=[]; size=0
                for request in req:
                    n=len(json.dumps(request))
                    if batch and (len(batch)>=100 or size+n>1500000):
                        try: service.write(service.sheets.spreadsheets().batchUpdate(spreadsheetId=sid,body={'requests':batch}))
                        except Exception as e: raise RuntimeError(f'Đã xác nhận {completed} sheet; batch tiếp theo chưa xác nhận: {e}') from e
                        completed+=len(batch); self.log(f'STT: đã xác nhận {completed} sheet'); batch=[]; size=0
                    batch.append(request); size+=n
                if batch:
                    try: service.write(service.sheets.spreadsheets().batchUpdate(spreadsheetId=sid,body={'requests':batch}))
                    except Exception as e: raise RuntimeError(f'Đã xác nhận {completed} sheet; batch tiếp theo chưa xác nhận: {e}') from e
                    completed+=len(batch)
                return completed
            def done(n):
                if project: project.event('Đánh STT',detail=f'{n} sheet, từ {start}'); project.save()
                self.add_log(f'Đánh STT: {n} sheet'); messagebox.showinfo('STT',f'Đã xử lý {n} sheet.')
            self.launch(work,done,'Đang đánh STT…',upload=True)
        except Exception as e: messagebox.showerror('STT',str(e))

    def open_backup_folder(self):
        if not self.project:
            return
        try:
            path = self.project.root / 'backups'
            path.mkdir(exist_ok=True)
            open_directory(path)
        except OSError as exc:
            messagebox.showerror('Sao lưu', str(exc), parent=self)

    def backup_project(self):
        if self.busy or not self.project or not self.service: messagebox.showinfo('Backup','Chọn dự án và đăng nhập trước.'); return
        sid=self.project.root.name; service=self.service; project=self.project
        path=project.root/'backups'/f'backup_{datetime.now():%Y%m%d-%H%M%S-%f}.xlsx'
        def work():
            import zipfile, io
            data=service.drive.files().export(fileId=sid,mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').execute(num_retries=3)
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                if 'xl/workbook.xml' not in z.namelist() or z.testzip(): raise ValueError('File backup lỗi.')
            path.parent.mkdir(parents=True,exist_ok=True); tmp=path.with_suffix('.tmp'); tmp.write_bytes(data); tmp.replace(path); return path
        def done(p):
            project.event('Backup XLSX',detail=str(p)); project.save(); save_json(p.with_suffix('.json'),project.data); self.render_catalog(); messagebox.showinfo('Backup',str(p))
        self.launch(work,done,'Đang tải backup XLSX…')
