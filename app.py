from __future__ import annotations
import csv
import json
import os
import queue
import threading
import tkinter as tk
import webbrowser
from collections import Counter
from datetime import datetime
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog, font as tkfont
from sheet_ops import WIDTHS, record_name, parse_cell, REPORT
from sheet_runner import SheetRunner
from core import scan, classify, spreadsheet_id
from google_service import login
from project_ui import AUTO_SYNC_MS, ProjectUI
from upload_history import UploadHistory
from platform_support import ensure_data_directory, open_directory, private_write

DATA = ensure_data_directory()
TOKEN = DATA / 'token.json'
CONFIG = DATA / 'config.json'
LOG = DATA / 'activity.log'
FILTERS = ['Tất cả', 'Chưa có', 'Đã có', 'Có một phần', 'Trùng nội bộ', 'Lỗi file', 'Chưa đối chiếu']
POLICY_LABELS = {
    'Chặn tệp trùng tab': 'skip',
    'Tạo tên khác khi trùng': 'rename',
    'Thêm hậu tố (mới)': 'new',
    'Thay sheet (đổi GID)': 'replace',
    'Thay nội dung (giữ GID)': 'content',
    'Thay sheet, giữ bản sao': 'backup',
}

BACKGROUND = '#F3F6F3'
SURFACE = '#FFFFFF'
INK = '#1E312A'
MUTED = '#52665C'
BORDER = '#CFDAD3'
ACCENT = '#216C54'
HEADER = '#1D4238'
ZOOM_LEVELS = (85, 100, 125, 150, 175, 200)
BASE_TEXT_SIZE = 16
MIN_WINDOW = (800, 560)
# Space for wider labels and taller rows as the font grows.
SPACE_PER_PIXEL = (48, 22)
SEARCH_DELAY_MS = 100
LARGE_TABLE_ROWS = 500


class TableRows:
    """Keep row IDs stable and apply filters by attaching existing items."""
    def __init__(self, tree):
        self.tree = tree
        self.rows = {}
        self.visible = ()

    def replace(self, rows):
        removed = self.rows.keys() - rows.keys()
        if removed:
            self.tree.delete(*removed)
            self.visible = None
        call = self.tree.tk.call
        widget = str(self.tree)
        # Pass Tcl lists directly to avoid formatting every cell twice.
        for iid, (values, tags) in rows.items():
            previous = self.rows.get(iid)
            if previous is None:
                call(widget, 'insert', '', 'end', '-id', iid, '-values', values, '-tags', tags)
                self.visible = None
            elif previous != (values, tags):
                call(widget, 'item', iid, '-values', values, '-tags', tags)
        self.rows = rows

    def show(self, items):
        visible = tuple(items)
        if self.visible != visible:
            selected = self.tree.selection()
            if selected:
                shown = set(visible)
                hidden = [iid for iid in selected if iid not in shown]
                if hidden:
                    self.tree.selection_remove(hidden)
            self.tree.set_children('', *visible)
            self.visible = visible


class App(ProjectUI, tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Excel → Google Sheets Manager 2.3')
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.screen_space = (sw - 32, sh - 72)
        self.auto_text_size = min(26, max(18, round(12 * float(self.tk.call('tk', 'scaling'))), round(sh / 75)))
        families = set(tkfont.families(self))
        self.ui_font = 'Segoe UI' if 'Segoe UI' in families else ('DejaVu Sans' if 'DejaVu Sans' in families else tkfont.nametofont('TkDefaultFont').actual('family'))
        self.mono_font = 'Consolas' if 'Consolas' in families else tkfont.nametofont('TkFixedFont').actual('family')
        self.configure(bg=BACKGROUND)
        self.service = None; self.remote = {}; self.entries = []; self.sid = None; self.editable = False
        self.scan_state = None; self.selected = set(); self.busy = False; self.events = queue.Queue(); self.stop = threading.Event()
        self.controls = []; self.manage_controls = []; self.read_controls = []; self.account = ''
        self.local_scan = None
        self.entries_online = False
        try: cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
        except Exception: cfg = {}
        if not isinstance(cfg, dict):
            cfg = {}
        zoom = cfg.get('ui_zoom')
        self.zoom = tk.IntVar(value=zoom if type(zoom) is int and zoom in ZOOM_LEVELS else 0)
        self.text_size = BASE_TEXT_SIZE
        self.table_columns = {}
        self.table_rows = {}
        self.view_timers = {}
        self.file_index = {}
        self.file_stats = Counter()
        self.visible_files = set()
        self.remote_index = {}
        self.history_summary_sid = None
        self.history_summary = ({}, {})
        self.upload_history_dirty = True
        self.saved_config = None
        self.access_snapshot = None
        self.link = tk.StringVar(value=cfg.get('link', '')); self.folder = tk.StringVar(value=cfg.get('folder', ''))
        self.credentials = tk.StringVar(value=cfg.get('credentials', '')); self.recursive = tk.BooleanVar(value=cfg.get('recursive', False))
        self.all_tabs = tk.BooleanVar(value=cfg.get('all_tabs', False)); self.filter = tk.StringVar(value='Tất cả')
        self.query = tk.StringVar(); self.policy = tk.StringVar(value=next(iter(POLICY_LABELS)))
        self.auth_status = tk.StringVar(value='Chưa đăng nhập')
        self.access_status = tk.StringVar(value='Chưa kiểm tra quyền' if self.link.get() else 'Chưa nhập link Google Sheets')
        self.summary = tk.StringVar(value='Chưa quét thư mục'); self.progress_text = tk.StringVar(value='Sẵn sàng')
        self.logged_out = cfg.get('logged_out', False)
        self.history = UploadHistory(DATA / 'upload_history.sqlite3')
        self.init_projects(DATA, cfg)
        self.make_ui()
        width = min(self.screen_space[0], max(1040, min(round(sw * 0.78), round(sh * 1.45))))
        height = min(self.screen_space[1], max(640, round(sh * 0.78)))
        self.geometry(f'{width}x{height}')
        self.set_zoom(self.zoom.get(), viewport=(width, height))
        self.bind('<Configure>', self.resize_auto)
        self.poll_timer = self.after(80, self.poll)
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.query.trace_add('write', lambda *_: self.schedule_search(self.tree, self.filter_files))
        self.filter.trace_add('write', lambda *_: self.filter_files())
        self.link.trace_add('write', self.link_changed)
        for var in (self.folder, self.recursive, self.all_tabs, self.credentials):
            var.trace_add('write', lambda *_: self.invalidate())
        if self.start_project:
            self.activate_project(self.start_project, refresh=False)
        self.login_timer = self.after(250, self.restore_login)
        self.sync_timer = self.after(AUTO_SYNC_MS, self.auto_project_sync)

    def configure_styles(self):
        style = ttk.Style(self)
        style.theme_use('clam')
        size = self.text_size
        self.text_font = tkfont.Font(self, family=self.ui_font, size=-size)
        self.bold_font = tkfont.Font(self, family=self.ui_font, size=-size, weight='bold')
        self.tab_font = tkfont.Font(self, family=self.ui_font, size=-(size - 1), weight='bold')
        self.title_font = tkfont.Font(self, family=self.ui_font, size=-(size + 5), weight='bold')
        self.log_font = tkfont.Font(self, family=self.mono_font, size=-size)
        self.option_add('*TCombobox*Listbox.font', self.text_font)
        self.option_add('*Menu.font', self.text_font)
        style.configure('.', font=self.text_font, background=SURFACE, foreground=INK, bordercolor=BORDER,
                        lightcolor=BORDER, darkcolor=BORDER, focuscolor=ACCENT)
        style.configure('Window.TFrame', background=BACKGROUND)
        style.configure('Header.TFrame', background=HEADER)
        style.configure('Title.TLabel', font=self.title_font, background=HEADER, foreground=SURFACE)
        style.configure('Header.TLabel', background=HEADER, foreground='#D3E9DC')
        style.configure('Section.TLabel', font=self.bold_font)
        style.configure('Muted.TLabel', foreground=MUTED)
        style.configure('Status.TLabel', background=BACKGROUND, foreground=MUTED)
        style.configure('Card.TFrame', relief='solid', borderwidth=1)
        style.configure('TButton', font=self.text_font, padding=(10, 4), width=0)
        style.map('TButton', background=[('active', '#EAF2ED'), ('disabled', '#F1F4F2')],
                  foreground=[('disabled', '#596C63')])
        style.configure('Accent.TButton', font=self.bold_font, background=ACCENT, foreground=SURFACE, bordercolor=ACCENT)
        style.map('Accent.TButton', background=[('disabled', '#E1EAE5'), ('pressed', HEADER), ('active', '#17533F')],
                  foreground=[('disabled', '#4D6257')], bordercolor=[('disabled', BORDER)])
        style.configure('Header.TButton', background='#2A5646', foreground=SURFACE, bordercolor='#628477',
                        lightcolor=HEADER, darkcolor=HEADER, focuscolor=SURFACE)
        style.map('Header.TButton', background=[('disabled', '#32594B'), ('active', '#3A6958')],
                  foreground=[('disabled', '#BDD6CA')])
        style.configure('Header.TMenubutton', background='#2A5646', foreground=SURFACE, bordercolor='#628477',
                        lightcolor=HEADER, darkcolor=HEADER, arrowcolor=SURFACE, padding=(9, 4))
        style.map('Header.TMenubutton', background=[('active', '#3A6958')])
        style.configure('TEntry', padding=(7, 4))
        style.configure('TCheckbutton', indicatorsize=12)
        style.configure('TCombobox', padding=(5, 4), arrowsize=13)
        style.map('TCombobox', fieldbackground=[('readonly', SURFACE), ('disabled', '#F1F4F2')],
                  selectbackground=[('readonly', SURFACE)], selectforeground=[('readonly', INK)])
        style.configure('TNotebook', background=BACKGROUND, borderwidth=1, tabmargins=(0, 0, 0, 0))
        style.configure('TNotebook.Tab', padding=(4, 5), font=self.tab_font)
        style.map('TNotebook.Tab', background=[('selected', SURFACE), ('active', '#E7EFE9'), ('!selected', '#E4ECE7')],
                  foreground=[('selected', ACCENT), ('!selected', MUTED)])
        row_height = self.text_font.metrics('linespace') + 10
        style.configure('Treeview', rowheight=row_height, fieldbackground=SURFACE, background=SURFACE)
        style.configure('Treeview.Heading', font=self.bold_font, padding=(8, 5), background='#EEF3EF')
        style.map('Treeview', background=[('selected', '#C8E8D9')], foreground=[('selected', '#163D2C')])
        style.configure('TScrollbar', arrowsize=14)
        style.configure('Horizontal.TProgressbar', background=ACCENT, troughcolor='#DCE7E0')

    def fitting_text_size(self, width, height):
        room = min((area - minimum) // step for area, minimum, step in zip(
            (width, height), MIN_WINDOW, SPACE_PER_PIXEL))
        return max(12, BASE_TEXT_SIZE + room)

    def scale_widgets(self, size):
        if size == self.text_size:
            return
        self.text_size = size
        self.text_font.configure(size=-size)
        self.bold_font.configure(size=-size)
        self.tab_font.configure(size=-(size - 1))
        self.title_font.configure(size=-(size + 5))
        self.log_font.configure(size=-size)

        ratio = size / BASE_TEXT_SIZE
        style = ttk.Style(self)
        style.configure('Treeview', rowheight=self.text_font.metrics('linespace') + round(10 * ratio))
        style.configure('Treeview.Heading', padding=(round(8 * ratio), round(5 * ratio)))
        style.configure('TButton', padding=(round(10 * ratio), round(4 * ratio)))
        style.configure('Header.TMenubutton', padding=(round(9 * ratio), round(4 * ratio)))
        style.configure('TEntry', padding=(round(7 * ratio), round(4 * ratio)))
        style.configure('TCheckbutton', indicatorsize=round(12 * ratio))
        style.configure('TCombobox', padding=(round(5 * ratio), round(4 * ratio)), arrowsize=round(13 * ratio))
        style.configure('TNotebook.Tab', padding=(round(4 * ratio), round(5 * ratio)))
        style.configure('TScrollbar', arrowsize=round(14 * ratio))
        for tree, columns in self.table_columns.items():
            for column, width, minimum in columns:
                tree.column(column, width=round(width * ratio), minwidth=round(minimum * ratio))

    def set_zoom(self, zoom, viewport=None):
        self.zoom.set(zoom)
        width, height = viewport or (self.winfo_width(), self.winfo_height())
        if zoom:
            requested = round(BASE_TEXT_SIZE * zoom / 100)
            size = min(requested, self.fitting_text_size(*self.screen_space))
            minimum = tuple(min(available, base + max(0, size - BASE_TEXT_SIZE) * step)
                            for available, base, step in zip(self.screen_space, MIN_WINDOW, SPACE_PER_PIXEL))
            self.minsize(*minimum)
            if width < minimum[0] or height < minimum[1]:
                self.geometry(f'{max(width, minimum[0])}x{max(height, minimum[1])}')
            self.scale_widgets(size)
            percent = zoom if size == requested else round(100 * size / BASE_TEXT_SIZE)
            self.zoom_button.configure(text=f'Cỡ {percent}%')
        else:
            self.minsize(*(min(available, base) for available, base in zip(self.screen_space, MIN_WINDOW)))
            self.scale_widgets(min(self.auto_text_size, self.fitting_text_size(width, height)))
            self.zoom_button.configure(text='Cỡ tự động')

    def schedule_search(self, tree, callback):
        delay = SEARCH_DELAY_MS if len(self.table_rows[tree].rows) > LARGE_TABLE_ROWS else 0
        self.schedule_view(callback, delay)

    def schedule_view(self, callback, delay):
        self.cancel_view(callback)

        def run():
            self.view_timers.pop(callback, None)
            callback()

        self.view_timers[callback] = self.after(delay, run) if delay else self.after_idle(run)

    def cancel_view(self, callback):
        timer = self.view_timers.pop(callback, None)
        if timer is not None:
            self.after_cancel(timer)

    def resize_auto(self, event):
        if event.widget is self and not self.zoom.get():
            self.schedule_view(self.fit_window, delay=0)

    def fit_window(self):
        if not self.zoom.get():
            size = self.fitting_text_size(self.winfo_width(), self.winfo_height())
            self.scale_widgets(min(self.auto_text_size, size))

    def step_zoom(self, direction):
        limit = self.fitting_text_size(*self.screen_space)
        levels = [level for level in ZOOM_LEVELS if round(BASE_TEXT_SIZE * level / 100) <= limit]
        current = self.zoom.get()
        if current not in levels:
            current = 100 * self.text_size / BASE_TEXT_SIZE
        if direction > 0:
            target = next((level for level in levels if level > current), None)
        else:
            target = next((level for level in reversed(levels) if level < current), None)
        if target is not None:
            self.set_zoom(target)
        return 'break'

    def make_zoom_menu(self, parent):
        self.zoom_button = ttk.Menubutton(parent, style='Header.TMenubutton', takefocus=True)
        self.zoom_button.grid(row=0, column=3, padx=(8, 0))
        menu = tk.Menu(self.zoom_button, tearoff=False, font=self.text_font)
        self.zoom_button.configure(menu=menu)
        menu.add_radiobutton(label='Tự động theo cửa sổ', variable=self.zoom, value=0,
                             command=lambda: self.set_zoom(0), accelerator='Ctrl+0')
        limit = self.fitting_text_size(*self.screen_space)
        for level in ZOOM_LEVELS:
            menu.add_radiobutton(label=f'{level}%', variable=self.zoom, value=level,
                                 command=lambda percent=level: self.set_zoom(percent),
                                 state='normal' if round(BASE_TEXT_SIZE * level / 100) <= limit else 'disabled')
        for key in ('plus', 'equal', 'KP_Add'):
            self.bind(f'<Control-{key}>', lambda _: self.step_zoom(1))
        for key in ('minus', 'KP_Subtract'):
            self.bind(f'<Control-{key}>', lambda _: self.step_zoom(-1))
        self.bind('<Control-0>', self.reset_zoom)

    def reset_zoom(self, _event):
        self.set_zoom(0)
        return 'break'

    def make_ui(self):
        self.configure_styles()
        header = ttk.Frame(self, style='Header.TFrame', padding=(16, 9))
        header.pack(fill='x')
        header.columnconfigure(1, weight=1)
        ttk.Label(header, text='Excel → Google Sheets', style='Title.TLabel').grid(row=0, column=0)
        ttk.Label(header, textvariable=self.auth_status, style='Header.TLabel', width=1, anchor='e').grid(
            row=0, column=1, sticky='ew', padx=8)
        account = ttk.Button(header, text='Tài khoản Google…', command=self.show_account, style='Header.TButton')
        account.grid(row=0, column=2)
        self.controls.append(account)
        self.make_zoom_menu(header)

        outer = ttk.Frame(self, style='Window.TFrame', padding=(14, 10, 14, 6))
        outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)
        self.make_setup(outer)
        self.notebook = ttk.Notebook(outer)
        self.notebook.grid(row=1, column=0, sticky='nsew')
        self.files_tab = ttk.Frame(self.notebook, padding=9)
        remote = ttk.Frame(self.notebook, padding=9)
        self.project_tab = ttk.Frame(self.notebook, padding=9)
        self.logs_tab = ttk.Frame(self.notebook, padding=9)
        self.notebook.add(self.files_tab, text='Tệp Excel')
        self.notebook.add(remote, text='Google Sheets')
        self.notebook.add(self.project_tab, text='Dự án')
        self.notebook.add(self.logs_tab, text='Nhật ký')
        self.notebook.enable_traversal()
        self.make_files_tab(self.files_tab)
        self.make_remote_tab(remote)
        self.make_project_tab(self.project_tab)
        self.make_logs_tab(self.logs_tab)
        self.catalog_ui(self.notebook)
        history = ttk.Frame(self.notebook, padding=9)
        self.notebook.add(history, text='Lịch sử tải lên')
        self.upload_history_tab = history
        self.notebook.bind('<<NotebookTabChanged>>', self.render_active_tab)
        history.columnconfigure(0, weight=1)
        history.rowconfigure(0, weight=1)
        self.history_tree = self.table(history, 0, [
            ('at', 'Thời gian', 205), ('account', 'Tài khoản', 175), ('file', 'Tệp Excel', 180),
            ('target', 'Tab đích', 150), ('policy', 'Chế độ', 190), ('status', 'Kết quả', 135),
            ('detail', 'Chi tiết', 360),
        ])

        bottom = ttk.Frame(outer, style='Window.TFrame')
        bottom.grid(row=2, column=0, sticky='ew', pady=(5, 0))
        bottom.columnconfigure(0, weight=1)
        ttk.Label(bottom, textvariable=self.progress_text, width=1, style='Status.TLabel').grid(
            row=0, column=0, sticky='ew')
        self.progress = ttk.Progressbar(bottom, mode='determinate', length=136)
        self.progress.grid(row=0, column=1, padx=(10, 6))
        self.stop_btn = self.btn(bottom, 'Dừng', self.request_stop, grid=(0, 2), locked=False)
        self.stop_btn.state(['disabled'])
        self.bind('<Control-f>', self.focus_search)
        self.update_summary()

    def make_setup(self, parent):
        setup = self.setup_area = ttk.Frame(parent, style='Window.TFrame')
        setup.grid(row=0, column=0, sticky='ew', pady=(0, 9))
        setup.columnconfigure((0, 1), weight=1, uniform='setup')
        sheet = ttk.Frame(setup, style='Card.TFrame', padding=(11, 7))
        sheet.grid(row=0, column=0, sticky='nsew', padx=(0, 5))
        sheet.columnconfigure(0, weight=1)
        folder = ttk.Frame(setup, style='Card.TFrame', padding=(11, 7))
        folder.grid(row=0, column=1, sticky='nsew', padx=(5, 0))
        folder.columnconfigure(0, weight=1)

        sheet_header = ttk.Frame(sheet)
        sheet_header.grid(row=0, column=0, sticky='ew')
        ttk.Label(sheet_header, text='Link Google Sheets', style='Section.TLabel').pack(side='left')
        self.project_bar(sheet_header)
        self.ent(sheet, self.link, 1, 0)
        sheet_actions = ttk.Frame(sheet)
        sheet_actions.grid(row=2, column=0, sticky='ew')
        self.btn(sheet_actions, 'Kiểm tra quyền', self.check_access)
        self.btn(sheet_actions, 'Mở trang tính', self.open_sheet)
        ttk.Label(sheet, textvariable=self.access_status, style='Muted.TLabel', width=1).grid(
            row=3, column=0, sticky='ew', pady=(2, 0))

        folder_header = ttk.Frame(folder)
        folder_header.grid(row=0, column=0, columnspan=2, sticky='ew')
        ttk.Label(folder_header, text='Thư mục Excel', style='Section.TLabel').pack(side='left')
        self.ent(folder, self.folder, 1, 0)
        self.btn(folder, 'Chọn thư mục…', self.choose_folder, grid=(1, 1))
        self.btn(folder, 'Quét và đối chiếu', self.refresh, grid=(2, 0), accent=True).grid_configure(sticky='w')
        options = ttk.Frame(folder)
        options.grid(row=3, column=0, columnspan=2, sticky='ew', pady=(2, 0))
        for text, variable in (('Gồm thư mục con', self.recursive), ('Mọi tab hiển thị', self.all_tabs)):
            check = ttk.Checkbutton(options, text=text, variable=variable)
            check.pack(side='left', padx=(0, 10))
            self.controls.append(check)

    def show_account(self):
        dialog = tk.Toplevel(self)
        dialog.title('Tài khoản Google')
        dialog.transient(self)
        dialog.resizable(False, False)
        panel = ttk.Frame(dialog, padding=14)
        panel.pack(fill='both', expand=True)
        panel.columnconfigure(0, weight=1)
        ttk.Label(panel, textvariable=self.auth_status, style='Section.TLabel', width=1).grid(
            row=0, column=0, columnspan=2, sticky='ew')
        ttk.Label(panel, text='Tệp OAuth JSON dành cho ứng dụng máy tính').grid(
            row=1, column=0, sticky='w', pady=(8, 2))
        entry = ttk.Entry(panel, textvariable=self.credentials, width=42, font=self.text_font)
        entry.grid(row=2, column=0, sticky='ew')
        self.btn(panel, 'Chọn tệp…', lambda: self.choose_credentials(dialog), grid=(2, 1), locked=False)
        actions = ttk.Frame(panel)
        actions.grid(row=3, column=0, columnspan=2, sticky='ew', pady=(8, 0))
        self.btn(actions, 'Đăng nhập', lambda: self.connect(False, dialog), accent=True, locked=False)
        self.btn(actions, 'Đổi tài khoản', lambda: self.connect(True, dialog), locked=False)
        self.btn(actions, 'Đăng xuất', lambda: self.logout(dialog), locked=False)
        self.btn(actions, 'Hướng dẫn OAuth', lambda: webbrowser.open(
            'https://developers.google.com/workspace/sheets/api/quickstart/python'), side='right', locked=False)
        dialog.bind('<Escape>', lambda _: dialog.destroy())
        entry.bind('<Return>', lambda _: self.connect(False, dialog))
        dialog.update_idletasks()
        x = self.winfo_rootx() + max(0, (self.winfo_width() - dialog.winfo_reqwidth()) // 2)
        y = self.winfo_rooty() + max(0, (self.winfo_height() - dialog.winfo_reqheight()) // 3)
        dialog.geometry(f'+{x}+{y}')
        dialog.wait_visibility()
        dialog.grab_set()
        entry.focus_set()

    def make_files_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        bar = ttk.Frame(parent)
        bar.grid(row=0, column=0, sticky='ew', pady=(0, 6))
        bar.columnconfigure(1, weight=1)
        ttk.Label(bar, text='Tìm tệp').grid(row=0, column=0, sticky='w', padx=(0, 6))
        self.search_entry = ttk.Entry(bar, textvariable=self.query, width=8, font=self.text_font)
        self.search_entry.grid(row=0, column=1, sticky='ew', padx=(0, 10))
        self.search_entry.bind('<Return>', lambda _: self.filter_files())
        ttk.Label(bar, text='Lọc').grid(row=0, column=2, sticky='w', padx=(0, 6))
        ttk.Combobox(bar, textvariable=self.filter, values=FILTERS, state='readonly', width=14, font=self.text_font).grid(
            row=0, column=3, sticky='ew', padx=(0, 10))
        self.btn(bar, 'Chọn kết quả', self.select_all, grid=(0, 4), locked=False)
        self.btn(bar, 'Bỏ chọn', self.clear_selection, grid=(0, 5), locked=False)
        self.btn(bar, 'Xuất CSV', self.export_csv, grid=(0, 6))

        self.tree = self.table(parent, 1, [
            ('n', 'STT', 55), ('file', 'Tên tệp Excel', 230), ('target', 'Tab đích', 200),
            ('status', 'Trạng thái', 124), ('history', 'Lịch sử tải lên', 230), ('detail', 'Chi tiết', 238)])
        for name, color in (
            ('Chưa có', '#EAF6EF'), ('Đã có', '#F0F3F6'), ('Có một phần', '#FFF2DA'),
            ('Trùng nội bộ', '#FCE8E8'), ('Lỗi file', '#FCE8E8'), ('Chưa đối chiếu', '#F8F7F1'),
        ):
            self.tree.tag_configure(name, background=color)
        self.tree.bind('<<TreeviewSelect>>', self.selection_changed)
        self.tree.bind('<Control-a>', lambda _: (self.select_all(), 'break')[1])
        self.tree.bind('<Double-1>', self.details)
        self.empty_files = ttk.Label(self.tree, style='Muted.TLabel', justify='center', padding=6)
        ttk.Label(parent, textvariable=self.summary, style='Muted.TLabel').grid(
            row=2, column=0, sticky='ew', pady=(4, 5))

        actions = ttk.Frame(parent, style='Card.TFrame', padding=(7, 4))
        actions.grid(row=3, column=0, sticky='ew')
        actions.columnconfigure(2, weight=1)
        ttk.Label(actions, text='Khi trùng tab').grid(row=0, column=0, padx=(0, 6))
        policy = ttk.Combobox(actions, textvariable=self.policy, values=list(POLICY_LABELS),
                              state='readonly', width=17, font=self.text_font)
        policy.grid(row=0, column=1, sticky='w')
        self.controls.append(policy)
        self.upload_missing = self.btn(actions, '', lambda: self.start_upload(True), grid=(0, 3), locked=False)
        self.upload_selected = self.btn(actions, '', lambda: self.start_upload(False), grid=(0, 4), accent=True, locked=False)
        self.upload_hint = tk.StringVar()
        ttk.Label(actions, textvariable=self.upload_hint, style='Muted.TLabel', width=1).grid(
            row=1, column=0, columnspan=5, sticky='ew', pady=(2, 0))
        self.policy.trace_add('write', lambda *_: self.update_buttons())

    def focus_search(self, _event):
        self.notebook.select(self.files_tab)
        self.search_entry.focus_set()
        self.search_entry.select_range(0, 'end')
        return 'break'

    def make_remote_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        settings = ttk.Frame(parent)
        settings.grid(row=0, column=0, sticky='ew', pady=(0, 6))
        self.manage_bar(settings)
        self.remote_query = tk.StringVar()
        self.remote_count = tk.StringVar()
        self.sheet_names = tk.StringVar()
        tools = ttk.Frame(settings)
        tools.pack(fill='x', pady=(4, 0))
        ttk.Label(tools, text='Tìm tab').pack(side='left', padx=(0, 6))
        search = ttk.Entry(tools, textvariable=self.remote_query, width=10, font=self.text_font)
        search.pack(side='left', expand=True, fill='x', padx=(0, 6))
        search.bind('<Return>', lambda _: self.filter_remote())
        ttk.Label(tools, textvariable=self.remote_count, style='Muted.TLabel').pack(side='left')
        self.utility_bar(tools)
        self.read_controls.append(self.btn(tools, 'Tên tab…', self.show_sheet_names, side='right'))
        self.manage_controls.append(self.btn(tools, 'Xóa tab…', self.delete_remote_sheets, side='right'))
        self.stats = tk.StringVar(value='Chưa đếm dòng')
        ttk.Label(settings, textvariable=self.stats, style='Muted.TLabel').pack(anchor='w')
        self.remote_tree = self.table(parent, 1, [
            ('n', 'STT', 55), ('name', 'Tên tab', 340), ('gid', 'GID', 120),
            ('state', 'Hiển thị', 100), ('size', 'Kích thước lưới', 150), ('rows', 'Số dòng', 92)])
        self.remote_query.trace_add('write', lambda *_: self.schedule_search(self.remote_tree, self.filter_remote))
        self.remote_tree.bind('<F2>', lambda _: self.rename_tab())
        self.remote_tree.bind('<Double-1>', self.open_remote_tab)
        self.remote_tree.bind('<Control-a>', lambda _: (self.remote_tree.selection_set(
            self.remote_tree.get_children()), 'break')[1])
        self.empty_remote = ttk.Label(self.remote_tree, text='Kiểm tra quyền truy cập để xem các tab.',
                                      style='Muted.TLabel', padding=6)
        self.render_remote()

        actions = ttk.Frame(parent)
        actions.grid(row=2, column=0, sticky='ew', pady=(6, 0))
        for label, command in (
            ('Xuất báo cáo', self.export_manage_report), ('Chạy lại lỗi', self.retry_manage),
            ('Tiếp tục', self.resume_manage),
        ):
            self.manage_controls.append(self.btn(actions, label, command, side='right'))
        self.manage_controls.append(self.btn(actions, 'Xem trước', lambda: self.start_manage(True)))
        self.manage_controls.append(self.btn(actions, 'Thực thi…', lambda: self.start_manage(False), accent=True))

    def manage_bar(self, parent):
        self.scope = tk.StringVar(value='Tab hồ sơ dạng số')
        self.mode = tk.StringVar(value='Chuẩn hóa form')
        self.widths = tk.StringVar(value=','.join(map(str, WIDTHS)))
        self.trim = tk.BooleanVar(value=False)
        self.delete_cols = tk.BooleanVar(value=False)
        self.template_name = tk.StringVar()
        self.fill_cell = tk.StringVar(value='E5')
        self.fill_text = tk.StringVar()
        self.descending = tk.BooleanVar(value=False)

        bar = ttk.Frame(parent)
        bar.pack(fill='x')
        for label, variable, values in (
            ('Thao tác', self.mode, ('Chuẩn hóa form', 'Áp dụng form mẫu', 'Điền nội dung',
                                    'Kiểm tra lỗi', 'Bỏ cố định', 'Sắp xếp tab')),
            ('Phạm vi', self.scope, ('Tab hồ sơ dạng số', 'Tab đã chọn', 'Tất cả tab')),
        ):
            ttk.Label(bar, text=label).pack(side='left')
            select = ttk.Combobox(bar, textvariable=variable, values=values, state='readonly',
                                  width=19, font=self.text_font)
            select.pack(side='left', padx=(6, 12))
            self.controls.append(select)
        self.manage_controls.append(self.btn(bar, 'Đổi tên tab…', self.rename_tab, side='right'))

        form = ttk.Frame(parent)
        template = ttk.Frame(parent)
        fill = ttk.Frame(parent)
        sort = ttk.Frame(parent)
        for row, label, variable, width in (
            (form, 'Rộng A:G (px)', self.widths, 26),
            (template, 'Tên tab mẫu', self.template_name, 23),
            (fill, 'Ô bắt đầu', self.fill_cell, 8),
            (fill, 'Nội dung điền', self.fill_text, 28),
        ):
            ttk.Label(row, text=label).pack(side='left')
            entry = ttk.Entry(row, textvariable=variable, width=width, font=self.text_font)
            entry.pack(side='left', padx=(6, 12), fill='x', expand=variable is self.fill_text)
            self.controls.append(entry)
        for row, label, variable in (
            (form, 'Xóa cột từ H', self.delete_cols), (form, 'Cắt hàng trống cuối tab', self.trim),
            (sort, 'Sắp xếp giảm dần', self.descending),
        ):
            check = ttk.Checkbutton(row, text=label, variable=variable)
            check.pack(side='left', padx=(0, 10))
            self.controls.append(check)
        self.manage_options = (
            (form, ('Chuẩn hóa form', 'Áp dụng form mẫu')),
            (template, ('Áp dụng form mẫu',)),
            (fill, ('Điền nội dung',)),
            (sort, ('Sắp xếp tab',)),
        )
        self.mode.trace_add('write', self.show_manage_options)
        self.show_manage_options()

    def show_manage_options(self, *_):
        for frame, modes in self.manage_options:
            if self.mode.get() in modes:
                frame.pack(fill='x', pady=(4, 0))
            else:
                frame.pack_forget()

    def make_logs_tab(self, parent):
        bar = ttk.Frame(parent)
        bar.pack(fill='x', pady=(0, 6))
        self.btn(bar, 'Mở thư mục nhật ký', self.open_data, side='right', locked=False)
        self.log_widget = tk.Text(parent, wrap='word', font=self.log_font, bg=SURFACE, fg=INK,
                                  padx=8, pady=6, relief='flat', highlightthickness=1,
                                  highlightbackground=BORDER, state='disabled')
        scrollbar = ttk.Scrollbar(parent, orient='vertical', command=self.log_widget.yview)
        self.log_widget.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side='right', fill='y')
        self.log_widget.pack(fill='both', expand=True)

    def job_path(self):
        import hashlib
        return DATA / ('job_'+hashlib.sha256((self.account+'|'+self.sid).encode()).hexdigest()[:24]+'.json')

    def new_job(self):
        mode={'Chuẩn hóa form':'form','Áp dụng form mẫu':'form','Điền nội dung':'fill','Kiểm tra lỗi':'scan','Bỏ cố định':'unfreeze','Sắp xếp tab':'sort'}[self.mode.get()]
        scope=self.scope.get(); tabs=sorted(self.remote.values(),key=lambda p:p.get('index',0)); selected=set(self.remote_tree.selection())
        ids=[p['sheetId'] for p in tabs if p['title']!=REPORT and (scope=='Tất cả tab' or scope=='Tab đã chọn' and str(p['sheetId']) in selected or scope=='Tab hồ sơ dạng số' and record_name(p['title']))]
        if not ids: raise ValueError('Không có tab phù hợp.')
        options={'batch':100,'descending':self.descending.get(),'records_only':scope=='Tab hồ sơ dạng số','trim':self.trim.get(),'delete_cols':self.delete_cols.get()}
        if mode=='form':
            w=[int(x.strip()) for x in self.widths.get().split(',')]
            if len(w)!=7 or any(not 20<=x<=2000 for x in w): raise ValueError('Nhập 7 độ rộng từ 20 đến 2000 px.')
            options['widths']=w
            if self.mode.get()=='Áp dụng form mẫu':
                template=next((p for p in tabs if p['title']==self.template_name.get().strip()),None)
                if not template: raise ValueError('Không tìm thấy tab mẫu.')
                options['template']=template['sheetId']; ids=[i for i in ids if i!=template['sheetId']]
        if mode=='fill':
            parse_cell(self.fill_cell.get())
            if not self.fill_text.get().strip(): raise ValueError('Nội dung không được trống.')
            options.update(cell=self.fill_cell.get().strip(),text=self.fill_text.get())
        if not ids: raise ValueError('Không có tab đích.')
        return dict(sid=self.sid,account=self.account,mode=mode,options=options,ids=ids,index=0,pending=[],results={})

    def start_manage(self,preview):
        if self.busy or not self.editable or not self.sid: return
        try:
            job=self.new_job(); path=self.job_path()
            if not preview and path.exists():
                old=json.loads(path.read_text(encoding='utf-8'))
                if old.get('pending'): raise ValueError('Checkpoint có ghi chưa xác nhận. Kiểm tra Google Sheets và lưu trữ file checkpoint thủ công trước khi chạy lượt mới: '+str(path))
                if old['index']<len(old['ids']) and not messagebox.askyesno('Lượt chưa hoàn tất','Bỏ tiến độ cũ và tạo lượt mới?'): return
            if not preview:
                note=''
                if job['mode']=='form': note='\nGhi lại 3 dòng tiêu đề, STT, khoảng số tờ và định dạng. '+('XÓA CỘT H TRỞ ĐI! ' if job['options']['delete_cols'] else 'Giữ H+. ')+('Cắt hàng đuôi trống. ' if job['options']['trim'] else '')
                if job['mode']=='fill': note='\nGHI ĐÈ cả giá trị và công thức: '+job['options']['cell']+' trở xuống.'
                if not messagebox.askyesno('Xác nhận',f'{self.mode.get()} — {len(job["ids"])} tab\nTrang tính: {self.sid}{note}\nNên sao lưu trước. Tiếp tục?'): return
            self.run_manage(job,preview)
        except Exception as e: messagebox.showerror('Quản lý tab',str(e))

    def saved_job(self):
        job=json.loads(self.job_path().read_text(encoding='utf-8'))
        if job['sid']!=self.sid or job['account']!=self.account: raise ValueError('Checkpoint khác tài khoản hoặc trang tính')
        if job.get('pending'): raise ValueError('Có ghi API chưa xác nhận. Kiểm tra tab và checkpoint trước khi chạy lại.')
        return job

    def resume_manage(self):
        try:
            job=self.saved_job()
            if job['index']>=len(job['ids']): raise ValueError('Lượt đã hoàn tất.')
            if messagebox.askyesno('Tiếp tục',f'Tiếp tục {job["mode"]}: {job["index"]}/{len(job["ids"])} tab?'): self.run_manage(job,False)
        except Exception as e: messagebox.showerror('Tiếp tục',str(e))

    def retry_manage(self):
        try:
            job=self.saved_job()
            if job['index']<len(job['ids']): raise ValueError('Hãy tiếp tục lượt đang dở trước.')
            ids=[int(i) for i,r in job['results'].items() if r['status']=='LỖI']
            if not ids: raise ValueError('Không có tab lỗi cần chạy lại.')
            job.update(ids=ids,index=0,results={},pending=[])
            if messagebox.askyesno('Chạy lại',f'Chạy lại {len(ids)} tab lỗi?'): self.run_manage(job,False)
        except Exception as e: messagebox.showerror('Chạy lại',str(e))

    def export_manage_report(self):
        try:
            path=self.job_path(); job=json.loads(path.read_text(encoding='utf-8'))
            dest=filedialog.asksaveasfilename(defaultextension='.csv',filetypes=[('CSV','*.csv')],initialfile='bao_cao_quan_ly_tab.csv')
            if not dest: return
            with open(dest,'w',encoding='utf-8-sig',newline='') as f:
                w=csv.writer(f); w.writerow(['ID','Tab','Kết quả','Chi tiết'])
                for i,r in job['results'].items(): w.writerow([i,r['name'],r['status'],r['detail']])
                for i in job.get('pending',[]): w.writerow([i,'','CHƯA XÁC NHẬN','Kiểm tra Google Sheets trước khi chạy lại'])
            self.add_log('Đã xuất báo cáo: '+dest)
        except Exception as e: messagebox.showerror('Báo cáo',str(e))

    def run_manage(self,job,preview):
        sid=self.sid; service=self.service; path=self.job_path()
        self.notebook.select(self.logs_tab); self.editable=False
        def work():
            access=service.access(sid)
            if not access[2]: raise PermissionError(access[3])
            runner=SheetRunner(service,sid,self.stop,self.log,lambda n,total,msg:self.events.put(('progress',(n,total,msg))))
            result=runner.run(job,path,preview)
            return result,service.access(sid)
        def done(value):
            result,access=value; self.apply_access(sid,access); self.reclassify(True)
            counts=Counter(r['status'] for r in result['results'].values())
            msg=('Xem trước — không ghi API' if preview else 'Kết quả')+f': {result["index"]}/{len(result["ids"])} tab | '+', '.join(f'{k}: {v}' for k,v in counts.items())
            self.add_log(msg); self.progress_text.set(msg); messagebox.showinfo('Kết quả',msg+'\nXem nhật ký để biết chi tiết.')
        self.launch(work,done,'Đang xử lý tab…',upload=True)

    def rename_tab(self):
        if self.busy or not self.sid or not self.editable:
            return
        selection = self.remote_tree.selection()
        if len(selection) != 1:
            messagebox.showinfo('Đổi tên', 'Chọn đúng một tab.', parent=self)
            return
        tab = next(p for p in self.remote.values() if str(p['sheetId']) == selection[0])
        name = simpledialog.askstring('Đổi tên tab', 'Tên mới:', initialvalue=tab['title'], parent=self)
        if name is not None:
            try:
                self.rename_changes({tab['sheetId']: name.strip()})
            except ValueError as exc:
                messagebox.showerror('Đổi tên', str(exc), parent=self)

    def ent(self,parent,var,r,c):
        entry = ttk.Entry(parent, textvariable=var, width=12, font=self.text_font)
        entry.grid(row=r, column=c, sticky='ew', pady=3)
        self.controls.append(entry)
        return entry

    def btn(self,parent,text,cmd,grid=None,side=None,accent=False,locked=True):
        b=ttk.Button(parent,text=text,command=cmd,style='Accent.TButton' if accent else 'TButton')
        if grid: b.grid(row=grid[0],column=grid[1],padx=3,pady=2,sticky='ew')
        else: b.pack(side=side or 'left',padx=3,pady=2)
        if locked: self.controls.append(b)
        return b

    def action_menu(self, parent, label, side='left', grid=None):
        button = ttk.Menubutton(parent, text=label)
        menu = tk.Menu(button, tearoff=False)
        button.configure(menu=menu)
        if grid:
            button.grid(row=grid[0], column=grid[1], padx=3, pady=2, sticky='ew')
        else:
            button.pack(side=side, padx=3, pady=2)
        self.controls.append(button)
        return button, menu

    def table(self, parent, row, columns, selectmode='extended'):
        frame = ttk.Frame(parent)
        frame.grid(row=row, column=0, sticky='nsew')
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        tree = ttk.Treeview(frame, columns=[name for name, _, _ in columns], show='headings',
                            selectmode=selectmode, height=4)
        measurements = []
        for name, label, width in columns:
            fixed = name in ('n', 'gid', 'status', 'state')
            anchor = 'center' if name in ('n', 'gid', 'state') else 'w'
            minimum = width if fixed else 75
            tree.heading(name, text=label, anchor=anchor)
            tree.column(name, width=width, minwidth=minimum, stretch=not fixed, anchor=anchor)
            measurements.append((name, width, minimum))
        self.table_columns[tree] = measurements
        self.table_rows[tree] = TableRows(tree)
        vertical = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        horizontal = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')
        return tree

    def save_config(self):
        config = dict(link=self.link.get(), folder=self.folder.get(), credentials=self.credentials.get(),
                      recursive=self.recursive.get(), all_tabs=self.all_tabs.get(), ui_zoom=self.zoom.get(),
                      project=self.project.root.name if self.project else None, logged_out=self.logged_out)
        self.save_project_prefs()
        if config != self.saved_config:
            private_write(CONFIG, json.dumps(config, ensure_ascii=False, indent=2))
            self.saved_config = config

    def invalidate(self):
        self.editable = False
        self.scan_state = None
        self.access_status.set('Cần kiểm tra lại quyền truy cập.' if self.link.get().strip() else 'Chưa nhập link Google Sheets')
        self.update_summary()

    def upload_candidates(self, missing=False):
        if missing:
            return [entry for entry in self.entries if entry.status == 'Chưa có']
        policy = POLICY_LABELS[self.policy.get()]
        return [self.entries[i] for i in sorted(self.selected)
                if self.entries[i].status in ('Chưa có', 'Đã có', 'Có một phần')
                and (policy != 'skip' or self.entries[i].status == 'Chưa có')]

    def update_buttons(self):
        chosen = len(self.upload_candidates())
        missing = self.file_stats['Chưa có']
        ready = not self.busy and self.service and self.editable and self.scan_state == self.current_scan()
        self.upload_selected.configure(text=f'Tải tệp đã chọn ({chosen})', state='normal' if ready and chosen else 'disabled')
        self.upload_missing.configure(text=f'Tải tệp chưa có ({missing})', state='normal' if ready and missing else 'disabled')
        if self.busy:
            hint = 'Đang xử lý. Theo dõi tiến độ ở thanh bên dưới.'
        elif not ready:
            if not self.folder.get().strip():
                hint = 'Chọn thư mục Excel, rồi bấm Quét và đối chiếu.'
            elif not self.service:
                hint = 'Mở Tài khoản Google để đăng nhập và tải tệp lên.'
            elif not self.link.get().strip():
                hint = 'Dán link Google Sheets để chọn trang tính đích.'
            elif self.scan_state != self.current_scan():
                hint = 'Bấm Quét và đối chiếu để cập nhật danh sách.'
            else:
                hint = 'Cần quyền chỉnh sửa trên trang tính để tải tệp lên.'
        elif chosen:
            hint = f'{chosen}/{len(self.selected)} tệp đã chọn đủ điều kiện tải lên.'
        elif self.selected:
            hint = 'Các tệp đã chọn không phù hợp với trạng thái hoặc cách xử lý tab trùng.'
        elif missing:
            hint = 'Chọn tệp trong bảng hoặc tải mọi tệp chưa có tab, kể cả tệp ngoài bộ lọc.'
        elif self.entries:
            hint = 'Chọn tệp trong bảng để xem tệp nào có thể tải lên.'
        else:
            hint = 'Chọn thư mục chứa tệp Excel rồi quét lại.'
        self.upload_hint.set(hint)
        can_manage = not self.busy and self.editable and self.sid
        for button in self.manage_controls:
            button.configure(state='normal' if can_manage else 'disabled')
        for button in self.read_controls:
            button.configure(state='normal' if self.sid and not self.busy else 'disabled')
        self.update_project_buttons()

    def choose_credentials(self, parent=None):
        p = filedialog.askopenfilename(parent=parent or self, title='Chọn tệp OAuth JSON',
                                       filetypes=[('OAuth JSON', '*.json')])
        if p: self.credentials.set(p)
    def choose_folder(self):
        p = filedialog.askdirectory(parent=self, title='Chọn thư mục chứa tệp Excel',
                                    initialdir=self.folder.get() or str(Path.home()))
        if p: self.folder.set(p)
    def open_sheet(self):
        try: webbrowser.open('https://docs.google.com/spreadsheets/d/'+spreadsheet_id(self.link.get())+'/edit')
        except Exception as e: messagebox.showerror('Link',str(e))
    def open_remote_tab(self,event):
        iid=self.remote_tree.identify_row(event.y)
        if iid and self.sid: webbrowser.open(f'https://docs.google.com/spreadsheets/d/{self.sid}/edit#gid={iid}')
    def open_data(self):
        try: open_directory(DATA)
        except Exception as e: messagebox.showerror('Thư mục nhật ký', str(e))
    def close(self):
        if self.busy:
            messagebox.showinfo('Đang chạy','Hãy bấm Dừng nếu đang đẩy, rồi chờ công việc hiện tại kết thúc.'); return
        self.save_config(); self.destroy()

    def destroy(self):
        for callback in tuple(getattr(self, 'view_timers', {})):
            self.cancel_view(callback)
        for name in ('poll_timer', 'login_timer', 'sync_timer'):
            timer = getattr(self, name, None)
            if timer is not None:
                self.after_cancel(timer)
        super().destroy()

    def log(self,msg): self.events.put(('log',msg))
    def add_log(self, msg):
        self.add_logs([msg])

    def add_logs(self, messages):
        if not messages:
            return
        stamp = datetime.now()
        lines = [f'[{stamp:%H:%M:%S}] {message}\n' for message in messages]
        self.log_widget.configure(state='normal')
        self.log_widget.insert('end', ''.join(lines))
        last_line = int(self.log_widget.index('end-1c').split('.')[0])
        if last_line > 2501:
            self.log_widget.delete('1.0', f'{last_line - 2500}.0')
        self.log_widget.see('end')
        self.log_widget.configure(state='disabled')
        try:
            fd = os.open(LOG, os.O_WRONLY | os.O_APPEND | os.O_CREAT, 0o600)
            with os.fdopen(fd, 'a', encoding='utf-8') as stream:
                stream.writelines(f'{stamp:%Y-%m-%d} {line}' for line in lines)
        except OSError:
            pass

    def launch(self, work, done, label, upload=False, quiet=False):
        if self.busy:
            return
        if not quiet:
            self.save_config()
        self.busy = True
        self.stop.clear()
        self.progress_text.set(label)
        self.progress.configure(value=0)
        for control in self.controls:
            control.state(['disabled'])
        self.stop_btn.configure(state='normal' if upload else 'disabled')
        self.update_buttons()

        def run():
            try:
                self.events.put(('done', (done, work(), None, quiet)))
            except Exception as exc:
                self.events.put(('done', (done, None, exc, quiet)))

        threading.Thread(target=run, daemon=True).start()

    def poll(self):
        logs = []
        progress = None
        for _ in range(100):
            try:
                kind, value = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == 'log':
                logs.append(value)
            elif kind == 'progress':
                progress = value
            elif kind == 'done':
                self.add_logs(logs)
                logs.clear()
                if progress is not None:
                    self.show_job_progress(*progress)
                    progress = None
                self.finish_work(*value)
        self.add_logs(logs)
        if progress is not None:
            self.show_job_progress(*progress)
        self.poll_timer = self.after(1 if not self.events.empty() else 80, self.poll)

    def show_job_progress(self, number, total, message):
        self.progress.configure(maximum=max(1, total), value=number)
        self.progress_text.set(message)

    def finish_work(self, callback, result, error, quiet):
        self.busy = False
        for control in self.controls:
            control.state(['!disabled'])
        self.stop_btn.configure(state='disabled')
        self.progress_text.set('Sẵn sàng')
        if error:
            if self.service is None:
                self.auth_status.set('Chưa đăng nhập / xác thực lỗi')
            if not self.editable:
                self.access_status.set('Chưa xác minh quyền — xem nhật ký')
            self.add_log('LỖI: ' + str(error))
            if quiet:
                self.mark_sync_error()
            else:
                messagebox.showerror('Lỗi', str(error))
        else:
            try:
                callback(result)
            except Exception as exc:
                self.add_log('LỖI: ' + str(exc))
                if quiet:
                    self.mark_sync_error()
                else:
                    messagebox.showerror('Lỗi', str(exc))
        self.update_buttons()

    def mark_sync_error(self):
        self.editable = False
        self.scan_state = None
        self.access_status.set('Đồng bộ lỗi · Dữ liệu có thể đã cũ')
        self.progress_text.set('Đồng bộ lỗi · Xem nhật ký để biết chi tiết')

    def restore_login(self):
        self.login_timer = None
        if not self.busy and not self.logged_out and TOKEN.is_file() and Path(self.credentials.get()).is_file():
            self.connect(False)

    def connect(self, force, parent=None):
        if self.busy:
            return
        path=Path(self.credentials.get());
        if not path.is_file():
            messagebox.showerror('Tài khoản Google', 'Chọn tệp OAuth JSON dành cho ứng dụng máy tính.', parent=parent or self)
            return
        if parent is not None:
            parent.destroy()
        self.service=None; self.remote={}; self.sid=None; self.editable=False; self.scan_state=None; self.auth_status.set('Đang xác thực…'); self.access_status.set('Chưa kiểm tra quyền'); self.render_remote(); self.reclassify(False)
        def work():
            service=login(path,TOKEN,force); return service,service.account()
        def done(result):
            self.service, user = result
            name = user.get('emailAddress') or user.get('displayName')
            self.account = name or 'Google'
            self.auth_status.set(name or 'Đã đăng nhập')
            self.logged_out = False
            self.save_config()
            self.add_log('Đăng nhập thành công: ' + self.account)
            if self.project:
                if self.folder.get().strip() and Path(self.folder.get()).is_dir():
                    self.refresh(show_files=self.notebook.select() != str(self.project_tab))
                else:
                    self.sync_project()
        self.launch(work,done,'Đang xác thực Google (trình duyệt)…')
    def logout(self, parent=None):
        if self.busy:
            return
        if parent is not None:
            parent.destroy()
        TOKEN.unlink(missing_ok=True)
        self.logged_out = True
        self.save_config()
        self.service=None; self.account=''; self.auth_status.set('Chưa đăng nhập'); self.remote={}; self.sid=None; self.editable=False; self.scan_state=None; self.access_status.set('Chưa kiểm tra quyền'); self.render_remote(); self.reclassify(False); self.update_buttons(); self.add_log('Đã xóa phiên đăng nhập cục bộ.')
    def apply_access(self, sid, access):
        name, tabs, editable, reason = access
        changed = self.sid != sid or self.remote != tabs
        previous = self.access_snapshot
        if changed:
            self.observe_project(sid, tabs.values())
        self.access_snapshot = (sid, name, editable, reason)
        self.sid, self.remote, self.editable = sid, tabs, editable
        status = f'{name} | {reason} | {len(tabs)} tab'
        if self.access_status.get() != status:
            self.access_status.set(status)
        if changed or previous != self.access_snapshot:
            self.add_log(status)
        if changed:
            self.render_remote()
        return changed

    def check_access(self):
        if self.busy:
            return
        if not self.service:
            messagebox.showinfo('Google', 'Đăng nhập Google trước.')
            return
        try:
            sid = spreadsheet_id(self.link.get())
        except ValueError as exc:
            messagebox.showerror('Link', str(exc))
            return
        self.editable = False
        self.scan_state = None
        self.access_status.set('Đang kiểm tra…')
        self.launch(lambda: self.service.access(sid), lambda access: self.accept_sync(sid, access),
                    'Đang kiểm tra quyền truy cập…')

    def accept_sync(self, sid, access):
        try:
            if spreadsheet_id(self.link.get()) != sid:
                return
        except ValueError:
            return
        changed = self.apply_access(sid, access)
        state = self.current_scan()
        self.scan_state = state if self.local_scan == state[1:4] else None
        if changed or not self.entries_online:
            self.reclassify(True)
        self.progress_text.set(f'Đã đồng bộ lúc {datetime.now():%H:%M:%S}')

    def current_scan(self): return (self.link.get(),self.folder.get(),self.recursive.get(),self.all_tabs.get(),self.credentials.get())
    def refresh(self, show_files=True):
        if self.busy:
            return
        origin = self.notebook.select()
        state=self.current_scan(); link,folder,recursive,all_tabs,_=state
        if not folder or not Path(folder).is_dir(): messagebox.showerror('Thư mục','Chọn thư mục Excel hợp lệ.'); return
        service = self.service
        self.editable = False
        self.scan_state = None
        def work():
            entries=scan(Path(folder),recursive,all_tabs); access=None; sid=None; err=None
            if service:
                try: sid=spreadsheet_id(link); access=service.access(sid)
                except Exception as e: err=str(e)
            return entries,sid,access,err
        def done(result):
            self.entries,sid,access,err=result; self.selected.clear()
            self.local_scan = state[1:4]
            if access: self.apply_access(sid,access); self.scan_state=state
            else:
                self.access_status.set('Chưa đối chiếu Google: ' + (err or 'chưa đăng nhập'))
                self.add_log(self.access_status.get())
            self.reclassify(bool(access))
            self.add_log(f'Quét {len(self.entries)} file Excel.')
            if show_files and self.notebook.select() == origin:
                self.notebook.select(self.files_tab)
        self.launch(work,done,'Đang quét Excel và đối chiếu…')
    def reclassify(self, online):
        self.entries_online = online
        classify(self.entries, self.remote, online)
        self.render_files()

    def render_files(self):
        self.refresh_history_summary()
        counts, latest = self.history_summary
        rows = {}
        self.file_index = {}
        self.file_stats = Counter()
        for i, entry in enumerate(self.entries):
            iid = str(i)
            targets = ', '.join(target for _, target in entry.targets)
            self.file_stats[entry.status] += 1
            self.file_index[iid] = (entry.status, f'{entry.path} {targets} {entry.detail}'.casefold())
            filename = entry.path.name.casefold()
            count = counts.get(filename, 0)
            past = f'{count} lượt thành công' if count else 'Chưa có lượt thành công'
            if filename in latest:
                past += ' | ' + latest[filename]
            values = (i + 1, entry.path.name, targets, entry.status, past if self.sid else '—', entry.detail)
            rows[iid] = (values, (entry.status,))
        self.table_rows[self.tree].replace(rows)
        self.filter_files()

    def filter_files(self):
        self.cancel_view(self.filter_files)
        query = self.query.get().casefold().strip()
        status = self.filter.get()
        rows = self.table_rows[self.tree]
        rows.show(iid for iid, (row_status, text) in self.file_index.items()
                  if (status == 'Tất cả' or status == row_status) and (not query or query in text))
        self.visible_files = {int(iid) for iid in rows.visible}
        selected = tuple(str(i) for i in self.selected if i in self.visible_files)
        if set(selected) != set(self.tree.selection()):
            self.tree.selection_set(selected)
        self.update_summary()

    def selection_changed(self, event=None):
        self.selected.difference_update(self.visible_files)
        self.selected.update(int(iid) for iid in self.tree.selection())
        self.update_summary()

    def select_all(self):
        self.filter_files()
        self.tree.selection_set(self.table_rows[self.tree].visible)
        self.selection_changed()

    def clear_selection(self):
        self.selected.clear()
        self.tree.selection_remove(self.tree.selection())
        self.update_summary()

    def update_summary(self):
        shown_count = len(self.visible_files)
        total = len(self.entries)
        selected = len(self.selected)
        stale = self.local_scan is not None and self.local_scan != self.current_scan()[1:4]
        if shown_count:
            self.empty_files.place_forget()
        else:
            if total:
                text = 'Không có tệp khớp tìm kiếm hoặc bộ lọc.'
            elif self.local_scan is not None and not stale:
                text = 'Không tìm thấy tệp .xlsx, .xlsm hoặc .xls trong thư mục.'
            else:
                text = 'Chưa có danh sách tệp Excel'
            self.empty_files.configure(text=text)
            self.empty_files.place(relx=0.5, rely=0.56, anchor='center')

        if total:
            counts = self.file_stats
            issues = counts['Lỗi file'] + counts['Trùng nội bộ']
            shown = f'{shown_count}/{total} tệp' if shown_count != total else f'{total} tệp'
            if stale:
                shown += ' từ lần quét trước'
            selection = f'{selected} đã chọn'
            hidden = selected - len(self.tree.selection())
            if hidden > 0:
                selection += f' ({hidden} ngoài bộ lọc)'
            parts = [shown, selection, f'{counts["Chưa có"]} chưa có', f'{counts["Đã có"]} đã có',
                     f'{counts["Có một phần"]} có một phần', f'{issues} lỗi hoặc trùng']
            self.summary.set('  ·  '.join(parts))
        else:
            self.summary.set('')
        self.update_buttons()
    def refresh_history_summary(self):
        if self.history_summary_sid != self.sid:
            self.history_summary = self.history.summaries(self.sid) if self.sid else ({}, {})
            self.history_summary_sid = self.sid
            self.upload_history_dirty = True

    def invalidate_upload_history(self):
        self.history_summary_sid = None
        self.upload_history_dirty = True
        self.render_histories()

    def render_active_tab(self, event=None):
        if self.notebook.select() == str(self.project_tab):
            self.setup_area.grid_remove()
        elif not self.setup_area.winfo_manager():
            self.setup_area.grid()
        self.load_catalog_if_visible()
        self.render_histories()

    def render_histories(self):
        if self.upload_history_dirty and self.notebook.select() == str(self.upload_history_tab):
            labels = {value: label for label, value in POLICY_LABELS.items()} | {'delete': 'Xóa tab'}
            events = self.history.rows(self.sid) if self.sid else ()
            rows = {str(i): ((at, account, file, target, labels.get(policy, policy), status, detail), ())
                    for i, (at, account, file, target, policy, status, detail) in enumerate(events)}
            table = self.table_rows[self.history_tree]
            table.replace(rows)
            table.show(rows)
            self.upload_history_dirty = False
        self.render_project_history()

    def render_remote(self):
        tabs = sorted(self.remote.values(), key=lambda tab: tab.get('index', 0))
        self.sheet_names.set(', '.join(tab['title'] for tab in tabs))
        counts = self.project.data['counts'] if self.project and self.project.root.name == self.sid else {}
        rows = {}
        self.remote_index = {}
        for n, tab in enumerate(tabs, 1):
            gid = str(tab['sheetId'])
            grid = tab.get('gridProperties', {})
            size = f'{grid.get("rowCount", "?")} × {grid.get("columnCount", "?")}'
            self.remote_index[gid] = tab['title'].casefold()
            rows[gid] = ((n, tab['title'], gid, 'Ẩn' if tab.get('hidden') else 'Có', size, counts.get(gid, '—')), ())
        self.table_rows[self.remote_tree].replace(rows)
        self.filter_remote()
        if hasattr(self, 'upload_history_tab') and self.history_summary_sid != self.sid:
            self.upload_history_dirty = True
            self.render_histories()
        self.render_catalog()

    def filter_remote(self):
        self.cancel_view(self.filter_remote)
        query = self.remote_query.get().strip().casefold()
        table = self.table_rows[self.remote_tree]
        table.show(iid for iid, name in self.remote_index.items() if not query or query in name)
        self.remote_count.set(f'{len(table.visible)}/{len(self.remote_index)} tab')
        if table.visible:
            self.empty_remote.place_forget()
        else:
            message = 'Không tìm thấy tab.' if self.remote_index else 'Kiểm tra quyền truy cập để xem các tab.'
            self.empty_remote.configure(text=message)
            self.empty_remote.place(relx=0.5, rely=0.56, anchor='center')

    def show_sheet_names(self):
        dialog=tk.Toplevel(self)
        dialog.title('Liệt kê danh sách sheet')
        dialog.geometry('800x160'); dialog.transient(self)
        frame=ttk.Frame(dialog,padding=12); frame.pack(fill='both',expand=True)
        ttk.Label(frame,text=f'Toàn bộ {len(self.remote)} sheet theo thứ tự trên trang tính (gồm sheet ẩn):').pack(anchor='w')
        entry=ttk.Entry(frame,textvariable=self.sheet_names,state='readonly')
        entry.pack(fill='x',pady=10)
        ttk.Button(frame,text='Sao chép danh sách',command=self.copy_sheet_names).pack(side='left')
        ttk.Button(frame,text='Đóng',command=dialog.destroy).pack(side='right')
        entry.focus_set(); entry.selection_range(0,'end')

    def delete_remote_sheets(self):
        if self.busy or not self.sid or not self.editable: return
        selected=set(self.remote_tree.selection())
        tabs=[p.copy() for p in self.remote.values() if str(p['sheetId']) in selected]
        if not tabs:
            messagebox.showinfo('Xóa sheet','Hãy chọn sheet trong bảng trước.',parent=self); return
        remaining=[p for p in self.remote.values() if str(p['sheetId']) not in selected]
        if not remaining or not any(not p.get('hidden') for p in remaining):
            messagebox.showerror('Xóa sheet','Phải giữ lại ít nhất một sheet hiển thị.',parent=self); return
        names='\n'.join(p['title'] for p in tabs)
        if not messagebox.askyesno('Xác nhận XÓA sheet',f'Trang tính: {self.sid}\nXóa vĩnh viễn {len(tabs)} sheet:\n{names}\n\nDữ liệu trên các sheet này sẽ bị xóa. Tiếp tục?',parent=self): return
        sid=self.sid; service=self.service; account=self.account
        def work():
            ids=[self.history.add(sid,account,'',p['title'],'delete','Đang xử lý / chưa xác nhận') for p in tabs]
            try:
                service.delete_sheets(sid,tabs)
            except Exception as exc:
                for event in ids: self.history.finish(event,'Chưa xác nhận',str(exc))
                self.log('Xóa sheet chưa hoàn tất: '+str(exc))
            else:
                for event in ids: self.history.finish(event,'Đã xóa')
                self.log(f'Đã xóa {len(tabs)} sheet: '+', '.join(p['title'] for p in tabs))
            try:
                return service.access(sid)
            except Exception as exc:
                self.log('Không cập nhật được danh sách sau khi xóa: ' + str(exc))
                return None
        def done(access):
            self.invalidate_upload_history()
            if access:
                self.apply_access(sid, access)
                self.reclassify(True)
            else:
                self.mark_sync_error()
                self.render_files()
        self.launch(work,done,'Đang xóa sheet…')

    def copy_sheet_names(self):
        text=self.sheet_names.get()
        if not text:
            messagebox.showinfo('Danh sách sheet','Chưa có danh sách sheet. Hãy nhập link và bấm Kiểm tra quyền.',parent=self)
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.progress_text.set(f'Đã sao chép tên {len(self.remote)} sheet.')

    def details(self,event):
        iid=self.tree.identify_row(event.y)
        if iid:
            e=self.entries[int(iid)]; messagebox.showinfo('Chi tiết',str(e.path)+'\n\n'+ '\n'.join(f'{s} → {t}' for s,t in e.targets)+'\n\n'+e.status+': '+e.detail)
    def export_csv(self):
        p=filedialog.asksaveasfilename(defaultextension='.csv',filetypes=[('CSV','*.csv')]);
        if not p: return
        try:
            with open(p,'w',encoding='utf-8-sig',newline='') as f:
                w=csv.writer(f); w.writerow(['File','Đường dẫn','Tab đích','Trạng thái','Chi tiết']); w.writerows([e.path.name,str(e.path),'; '.join(t for _,t in e.targets),e.status,e.detail] for e in self.entries)
            self.add_log('Đã xuất CSV: '+p)
        except Exception as e: messagebox.showerror('CSV',str(e))
    def request_stop(self): self.stop.set(); self.progress_text.set('Đang dừng an toàn…'); self.add_log('Đã yêu cầu dừng.')
    def start_upload(self,missing):
        if self.busy:
            return
        if not self.service or not self.editable or self.scan_state!=self.current_scan(): messagebox.showerror('Đẩy','Hãy quét và kiểm tra quyền lại.'); return
        chosen=self.upload_candidates(missing)
        policy='skip' if missing else POLICY_LABELS[self.policy.get()]
        if not chosen: messagebox.showinfo('Đẩy','Không có file hợp lệ cần đẩy.'); return
        note = {
            'skip': 'Chỉ tải các tệp có toàn bộ tên tab đích còn trống.',
            'rename': 'Tạo tên khác khi tên đích đã tồn tại.',
            'new': 'Thêm hậu tố (mới) vào tên mọi tab vừa tải lên.',
            'replace': 'XÓA tab đích trùng tên và tạo tab mới. GID thay đổi. Tham chiếu tới tab cũ có thể bị lỗi.',
            'content': 'GHI ĐÈ ô, công thức và định dạng trong tab trùng tên. Giữ GID. Biểu đồ và ảnh hiện có vẫn được giữ.',
            'backup': 'Đổi tên tab đích thành bản lưu rồi tạo tab mới với tên đích.',
        }[policy]
        scope = 'Tệp chưa có tab trong toàn bộ danh sách' if missing else 'Tệp đã chọn'
        if not messagebox.askyesno(
            'Xác nhận tải lên',
            f'Tài khoản: {self.account}\nTrang tính: {self.sid}\n{scope}\n'
            f'{len(chosen)} tệp / {sum(len(e.targets) for e in chosen)} tab dự kiến\n{note}\n\nTiếp tục?',
            parent=self,
        ):
            return
        sid=self.sid; service=self.service; account=self.account; self.editable=False
        def work():
            ok=skip=errors=processed=0; total=len(chosen)
            for i,e in enumerate(chosen):
                if self.stop.is_set(): break
                self.events.put(('progress',(i,total,f'{i+1}/{total}: {e.path.name}'))); self.log(f'[{i+1}/{total}] {e.path.name}')
                try:
                    a,b,c=service.upload(sid,e,policy,self.log,self.history,account); ok+=a; skip+=b; errors+=bool(c)
                    if c: self.log('  Có lỗi/cảnh báo; kiểm tra trước khi chạy lại.')
                except Exception as exc: errors+=1; self.log('  ! '+str(exc))
                processed+=1; self.events.put(('progress',(processed,total,f'Đã xử lý {processed}/{total} file')))
            try: access=service.access(sid); err=None
            except Exception as exc: access=None; err=str(exc)
            return ok,skip,errors,processed,total,access,err
        def done(result):
            ok,skip,errors,processed,total,access,err=result
            self.invalidate_upload_history()
            if access:
                self.apply_access(sid, access)
                self.reclassify(True)
            else:
                self.mark_sync_error()
                self.reclassify(False)
                self.add_log('Không cập nhật được danh sách sau khi tải lên: ' + str(err))
            msg=f'Đã xử lý {processed}/{total} file | Đẩy {ok} tab | Bỏ qua {skip} tab | {errors} file có lỗi/cảnh báo'
            self.add_log(msg); self.progress_text.set(msg); messagebox.showinfo('Kết quả',msg+'\nXem nhật ký để kiểm tra chi tiết.')
        self.launch(work,done,'Bắt đầu đẩy…',upload=True)

if __name__=='__main__': App().mainloop()
