from __future__ import annotations
import csv
import json
import os
import queue
import re
import threading
import tkinter as tk
import webbrowser
from collections import Counter
from datetime import datetime
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog, font as tkfont
from sheet_ops import (DEFAULT_FORM_DELETE_FROM, DEFAULT_FORM_HIDE_FROM, WIDTHS, REPORT,
                       form_columns, parse_cell)
from sheet_runner import SheetRunner, Stopped
from folio_tools import write_folio_report
from record_checks import write_audit_job_report, write_issue_report
from excel_reports import write_cell_issue_report, write_duplicate_report
from core import scan, classify, spreadsheet_id
from google_service import login
from project_ui import AUTO_SYNC_MS, ProjectUI
from project_tools import tab_color, tab_color_label, tab_statistics, tabs_in_scope
from platform_support import ensure_data_directory, open_directory, private_write

DATA = ensure_data_directory()
TOKEN = DATA / 'token.json'
CONFIG = DATA / 'config.json'
LOG = DATA / 'activity.log'
TAB_STATISTICS = 'Thống kê màu và hồ sơ thiếu'
AUDIT_CHECK = 'Kiểm tra tổng quát'
FILTERS = ['Tất cả', 'Chưa có', 'Đã có', 'Có một phần', 'Trùng nội bộ', 'Lỗi file', 'Chưa đối chiếu']
POLICY_LABELS = {
    'Chặn tệp trùng tab': 'skip',
    'Tạo tên khác khi trùng': 'rename',
    'Thêm hậu tố (mới)': 'new',
    'Thay sheet (đổi GID)': 'replace',
    'Thay nội dung (giữ GID)': 'content',
    'Thay sheet, giữ bản sao': 'backup',
}

BACKGROUND = '#F5F8F8'
SURFACE = '#FFFFFF'
INK = '#263C44'
MUTED = '#4F6871'
BORDER = '#CEDDDF'
ACCENT = '#286F63'
TOOLBAR = '#ECF4F4'
PANE_HEADER = '#EFF7F2'
SHEETS_HEADER = '#EFF5FA'
ZOOM_LEVELS = (85, 100, 125, 150, 175, 200)
BASE_TEXT_SIZE = 14
MIN_WINDOW = (800, 560)
MIN_PANE_WIDTH = 300
# Space for wider labels and taller rows as the font grows.
SPACE_PER_PIXEL = (48, 22)
SEARCH_DELAY_MS = 100
LARGE_TABLE_ROWS = 500


class TableRows:
    """Keep row IDs stable and apply filters by attaching existing items."""
    def __init__(self, tree, tree_column=False):
        self.tree = tree
        self.tree_column = tree_column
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
            if previous == (values, tags):
                continue
            options = ('-text', values[0], '-values', values[1:]) if self.tree_column else ('-values', values)
            if previous is None:
                call(widget, 'insert', '', 'end', '-id', iid, *options, '-tags', tags)
                self.visible = None
            else:
                call(widget, 'item', iid, *options, '-tags', tags)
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
        self.auto_text_size = min(20, max(14, round(10 * float(self.tk.call('tk', 'scaling'))), round(sh / 90)))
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
        self.saved_config = None
        self.access_snapshot = None
        self.link = tk.StringVar(value=cfg.get('link', '')); self.folder = tk.StringVar(value=cfg.get('folder', ''))
        self.credentials = tk.StringVar(value=cfg.get('credentials', '')); self.recursive = tk.BooleanVar(value=cfg.get('recursive', False))
        self.all_tabs = tk.BooleanVar(value=cfg.get('all_tabs', False)); self.filter = tk.StringVar(value='Tất cả')
        self.query = tk.StringVar(); self.policy = tk.StringVar(value=next(iter(POLICY_LABELS)))
        self.auth_status = tk.StringVar(value='Chưa đăng nhập')
        self.access_status = tk.StringVar(value='Chưa kiểm tra quyền' if self.link.get() else 'Chưa nhập link Google Sheets')
        self.summary = tk.StringVar(value='Chưa quét thư mục'); self.progress_text = tk.StringVar(value='Sẵn sàng')
        self.form_delete_from = tk.StringVar(value=cfg.get('form_delete_from', DEFAULT_FORM_DELETE_FROM))
        self.form_hide_from = tk.StringVar(value=cfg.get('form_hide_from', DEFAULT_FORM_HIDE_FROM))
        self.logged_out = cfg.get('logged_out', False)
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
        self.title_font = tkfont.Font(self, family=self.ui_font, size=-(size + 1), weight='bold')
        self.log_font = tkfont.Font(self, family=self.mono_font, size=-size)
        self.option_add('*TCombobox*Listbox.font', self.text_font)
        self.option_add('*Menu.font', self.text_font)
        style.configure('.', font=self.text_font, background=SURFACE, foreground=INK, bordercolor=BORDER,
                        lightcolor=BORDER, darkcolor=BORDER, focuscolor=ACCENT)
        style.configure('Toolbar.TFrame', background=TOOLBAR)
        style.configure('PaneHeader.TFrame', background=PANE_HEADER)
        style.configure('PaneTitle.TLabel', font=self.title_font, background=PANE_HEADER, foreground='#27594E')
        style.configure('PaneMeta.TLabel', background=PANE_HEADER, foreground=MUTED)
        style.configure('Sheets.PaneHeader.TFrame', background=SHEETS_HEADER)
        style.configure('Sheets.PaneTitle.TLabel', background=SHEETS_HEADER, foreground='#325B77')
        style.configure('Sheets.PaneMeta.TLabel', background=SHEETS_HEADER)
        style.configure('Section.TLabel', font=self.bold_font)
        style.configure('Muted.TLabel', foreground=MUTED)
        style.configure('Status.TLabel', background=TOOLBAR, foreground=MUTED)
        style.configure('Ready.TLabel', background=TOOLBAR, foreground='#4E8076')
        style.configure('Busy.TLabel', background=TOOLBAR, foreground='#986425')
        style.configure('Card.TFrame', relief='solid', borderwidth=1)
        style.configure('TButton', font=self.text_font, padding=(7, 3), width=0, bordercolor='#BBD0D3')
        style.map('TButton', background=[('disabled', '#F1F5F5'), ('pressed', '#DEEEEA'), ('active', '#EDF6F4')],
                  foreground=[('disabled', '#65787C')])
        style.configure('Accent.TButton', font=self.bold_font, background=ACCENT, foreground=SURFACE,
                        bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT, focuscolor='#C7EBE2')
        style.map('Accent.TButton', background=[('disabled', '#E3EEEB'), ('pressed', '#20584E'), ('active', '#246458')],
                  foreground=[('disabled', MUTED)], bordercolor=[('disabled', '#CEDFDC')],
                  lightcolor=[('disabled', '#CEDFDC')], darkcolor=[('disabled', '#CEDFDC')])
        style.configure('TMenubutton', width=0, arrowcolor='#3D676D', padding=(7, 3), bordercolor='#BBD0D3')
        style.map('TMenubutton', background=[('disabled', '#F1F5F5'), ('pressed', '#DEEEEA'), ('active', '#EDF6F4')],
                  foreground=[('disabled', '#65787C')])
        style.configure('TEntry', padding=(6, 3), fieldbackground=SURFACE, bordercolor='#BED0D4')
        style.map('TEntry', fieldbackground=[('disabled', '#EFF4F4')], bordercolor=[('focus', '#59938A')])
        style.configure('TCheckbutton', indicatorsize=12)
        style.configure('TCombobox', padding=(5, 3), arrowsize=12, background='#F3F7F7', arrowcolor='#3D676D')
        style.map('TCombobox', fieldbackground=[('readonly', SURFACE), ('disabled', '#EFF4F4')],
                  selectbackground=[('readonly', SURFACE)], selectforeground=[('readonly', INK)])
        style.configure('TNotebook', background=TOOLBAR, borderwidth=1, tabmargins=(6, 0, 0, 0))
        style.configure('TNotebook.Tab', padding=(12, 5), font=self.tab_font)
        style.map('TNotebook.Tab', background=[('selected', '#DCEEE7'), ('active', '#E3EFF2'), ('!selected', TOOLBAR)],
                  foreground=[('selected', ACCENT), ('!selected', MUTED)])
        row_height = self.text_font.metrics('linespace') + 7
        style.configure('Treeview', rowheight=row_height, fieldbackground=SURFACE, background=SURFACE,
                        borderwidth=0, relief='flat')
        style.configure('Treeview.Heading', font=self.bold_font, padding=(6, 4), background='#E9F0F3',
                        borderwidth=1, relief='flat')
        style.map('Treeview', background=[('selected', '#D5E9EC')], foreground=[('selected', '#224C57')])
        style.configure('TScrollbar', arrowsize=12, background='#C8D9DE', troughcolor=BACKGROUND,
                        bordercolor=BACKGROUND, lightcolor='#C8D9DE', darkcolor='#C8D9DE', arrowcolor=MUTED)
        style.map('TScrollbar', background=[('active', '#A5C2C9')])
        style.configure('Horizontal.TProgressbar', background=ACCENT, troughcolor='#DCEAE9')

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
        self.title_font.configure(size=-(size + 1))
        self.log_font.configure(size=-size)

        ratio = size / BASE_TEXT_SIZE
        style = ttk.Style(self)
        style.configure('Treeview', rowheight=self.text_font.metrics('linespace') + round(7 * ratio))
        style.configure('Treeview.Heading', padding=(round(6 * ratio), round(4 * ratio)))
        style.configure('TButton', padding=(round(7 * ratio), round(3 * ratio)))
        style.configure('TMenubutton', padding=(round(7 * ratio), round(3 * ratio)))
        style.configure('TEntry', padding=(round(6 * ratio), round(3 * ratio)))
        style.configure('TCheckbutton', indicatorsize=round(12 * ratio))
        style.configure('TCombobox', padding=(round(5 * ratio), round(3 * ratio)), arrowsize=round(12 * ratio))
        style.configure('TNotebook.Tab', padding=(round(12 * ratio), round(5 * ratio)))
        style.configure('TScrollbar', arrowsize=round(12 * ratio))
        for tree, columns in self.table_columns.items():
            for column, width, minimum in columns:
                tree.column(column, width=round(width * ratio), minwidth=round(minimum * ratio))
        for pane in self.workspace.panes():
            self.workspace.paneconfigure(pane, minsize=round(MIN_PANE_WIDTH * ratio))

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
        self.zoom_button = ttk.Menubutton(parent, width=0, takefocus=True)
        self.zoom_button.pack(side='right', padx=(4, 0))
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
        toolbar = ttk.Frame(self, style='Toolbar.TFrame', padding=(6, 4))
        toolbar.pack(fill='x')
        self.btn(toolbar, 'Thư mục Excel…', self.choose_folder)
        self.btn(toolbar, 'Google Sheets…', self.show_sheet_connection)
        ttk.Separator(toolbar, orient='vertical').pack(side='left', fill='y', padx=5, pady=4)
        self.btn(toolbar, 'Quét và đối chiếu', self.refresh, accent=True)
        _, menu = self.action_menu(toolbar, 'Hiển thị', locked=False)
        for label, mode in (('Hai khung', 'both'), ('Tệp Excel', 'files'), ('Google Sheets', 'sheets')):
            menu.add_command(label=label, command=lambda value=mode: self.choose_workspace_view(value))
        menu.add_separator()
        menu.add_command(label='Chia đều hai khung', command=self.balance_workspace)
        self.make_zoom_menu(toolbar)
        self.btn(toolbar, 'Tài khoản…', self.show_account, side='right')
        ttk.Separator(self).pack(fill='x')

        self.notebook = ttk.Notebook(self)
        self.workspace_tab = ttk.Frame(self.notebook)
        self.project_tab = ttk.Frame(self.notebook, padding=10)
        self.logs_tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.workspace_tab, text='Đối chiếu')
        self.notebook.add(self.project_tab, text='Dự án')
        self.notebook.add(self.logs_tab, text='Nhật ký')
        self.notebook.enable_traversal()
        self.workspace = tk.PanedWindow(self.workspace_tab, orient='horizontal', bg=BORDER,
                                        borderwidth=0, sashwidth=7, sashcursor='sb_h_double_arrow')
        self.workspace.pack(fill='both', expand=True)
        self.files_pane = ttk.Frame(self.workspace)
        self.sheets_pane = ttk.Frame(self.workspace)
        self.workspace_mode = None
        self.split_fraction = 0.54
        self.make_files_pane(self.files_pane)
        self.make_sheets_pane(self.sheets_pane)
        self.make_project_tab(self.project_tab)
        self.make_logs_tab(self.logs_tab)
        self.workspace.bind('<Double-Button-1>', lambda _: self.balance_workspace())

        bottom = ttk.Frame(self, style='Toolbar.TFrame', padding=(8, 3))
        bottom.pack(side='bottom', fill='x')
        ttk.Separator(self).pack(side='bottom', fill='x')
        self.notebook.pack(fill='both', expand=True)
        bottom.columnconfigure(1, weight=1)
        self.status_light = ttk.Label(bottom, text='●', style='Ready.TLabel')
        self.status_light.grid(row=0, column=0, padx=(0, 6))
        ttk.Label(bottom, textvariable=self.progress_text, width=1, style='Status.TLabel').grid(
            row=0, column=1, sticky='ew')
        self.progress = ttk.Progressbar(bottom, mode='determinate', length=98)
        self.progress.grid(row=0, column=2, padx=(8, 4))
        self.stop_btn = self.btn(bottom, 'Dừng', self.request_stop, grid=(0, 3), locked=False)
        self.stop_btn.state(['disabled'])
        ttk.Label(bottom, textvariable=self.auth_status, width=23, style='Status.TLabel', anchor='e').grid(
            row=0, column=4, padx=(8, 0), sticky='e')
        self.bind('<Control-f>', self.focus_search)
        self.show_workspace('both')
        self.update_summary()

    def show_workspace(self, mode=None):
        if mode is not None and mode != self.workspace_mode:
            if self.workspace_mode == 'both' and self.workspace.winfo_width() > MIN_PANE_WIDTH * 2:
                self.split_fraction = self.workspace.sash_coord(0)[0] / self.workspace.winfo_width()
            for pane in self.workspace.panes():
                self.workspace.forget(pane)
            minimum = round(MIN_PANE_WIDTH * self.text_size / BASE_TEXT_SIZE)
            for pane, hidden_in in ((self.files_pane, 'sheets'), (self.sheets_pane, 'files')):
                if mode != hidden_in:
                    self.workspace.add(pane, minsize=minimum, stretch='always')
            split = mode == 'both'
            self.tree.configure(displaycolumns=('n', 'file', 'status', 'target') if split else '#all')
            self.remote_tree.configure(displaycolumns=('n', 'name', 'state', 'rows') if split else '#all')
            self.workspace_mode = mode
            if split:
                self.schedule_view(self.place_workspace_sash, 0)
        self.notebook.select(self.workspace_tab)

    def choose_workspace_view(self, mode):
        if self.manage_panel.winfo_manager():
            self.manage_panel.grid_remove()
            self.manage_toggle.configure(text='Quản lý tab…')
        self.show_workspace(mode)

    def place_workspace_sash(self):
        if self.workspace_mode == 'both' and self.workspace.winfo_width() > 1:
            self.workspace.sash_place(0, round(self.workspace.winfo_width() * self.split_fraction), 0)

    def balance_workspace(self):
        self.choose_workspace_view('both')
        self.split_fraction = 0.5
        self.schedule_view(self.place_workspace_sash, 0)
        return 'break'

    def show_sheet_connection(self):
        dialog = tk.Toplevel(self)
        dialog.title('Kết nối Google Sheets')
        dialog.transient(self)
        panel = ttk.Frame(dialog, padding=14)
        panel.pack(fill='both', expand=True)
        ttk.Label(panel, text='Link hoặc ID trang tính', style='Section.TLabel').pack(anchor='w')
        link = tk.StringVar(dialog, value=self.link.get())
        entry = ttk.Entry(panel, textvariable=link, width=46, font=self.text_font)
        entry.pack(fill='x', pady=(5, 8))
        ttk.Label(panel, textvariable=self.access_status, style='Muted.TLabel', width=1).pack(fill='x')
        actions = ttk.Frame(panel)
        actions.pack(fill='x', pady=(8, 0))

        def connect_link():
            if self.busy:
                return
            value = link.get().strip()
            try:
                spreadsheet_id(value)
            except ValueError as exc:
                messagebox.showerror('Google Sheets', str(exc), parent=dialog)
                return
            self.link.set(value)
            self.save_config()
            dialog.destroy()
            self.check_access()

        self.btn(actions, 'Kết nối', connect_link, accent=True, side='right', locked=False)
        self.btn(actions, 'Đóng', dialog.destroy, side='right', locked=False)
        self.btn(actions, 'Mở trên trình duyệt', lambda: self.open_sheet(link.get()), locked=False)
        entry.bind('<Return>', lambda _: connect_link())
        dialog.bind('<Escape>', lambda _: dialog.destroy())
        dialog.grab_set()
        entry.focus_set()
        entry.selection_range(0, 'end')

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

    def make_files_pane(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, minsize=39)
        parent.rowconfigure(3, weight=1)
        header = ttk.Frame(parent, style='PaneHeader.TFrame', padding=(8, 4))
        header.grid(row=0, column=0, sticky='ew')
        ttk.Label(header, text='Tệp Excel', style='PaneTitle.TLabel').pack(side='left')
        _, options = self.action_menu(header, 'Tùy chọn', side='right')
        options.add_command(label='Chọn kết quả', command=self.select_all, accelerator='Ctrl+A')
        options.add_command(label='Bỏ chọn', command=self.clear_selection)
        options.add_command(label='Xuất CSV…', command=self.export_csv)
        options.add_separator()
        options.add_checkbutton(label='Gồm thư mục con', variable=self.recursive)
        options.add_checkbutton(label='Mọi tab hiển thị', variable=self.all_tabs)
        ttk.Label(parent, textvariable=self.folder, width=1, style='PaneMeta.TLabel', padding=(8, 1)).grid(
            row=1, column=0, sticky='ew')

        bar = ttk.Frame(parent, padding=(7, 4))
        bar.grid(row=2, column=0, sticky='ew')
        bar.columnconfigure(1, weight=1)
        ttk.Label(bar, text='Tìm tệp').grid(row=0, column=0, sticky='w', padx=(0, 5))
        self.search_entry = ttk.Entry(bar, textvariable=self.query, width=5, font=self.text_font)
        self.search_entry.grid(row=0, column=1, sticky='ew', padx=(0, 7))
        self.search_entry.bind('<Return>', lambda _: self.filter_files())
        ttk.Combobox(bar, textvariable=self.filter, values=FILTERS, state='readonly', width=13, font=self.text_font).grid(
            row=0, column=2, sticky='e')

        self.tree = self.table(parent, 3, [
            ('n', 'STT', 43), ('file', 'Tên tệp', 164), ('status', 'Trạng thái', 104),
            ('target', 'Tab đích', 150), ('detail', 'Chi tiết', 230)])
        for name, color in (
            ('Chưa có', '#E9F5EE'), ('Đã có', '#EEF4F9'), ('Có một phần', '#FBF1DF'),
            ('Trùng nội bộ', '#F8EAEA'), ('Lỗi file', '#F8EAEA'), ('Chưa đối chiếu', '#F7F5EF'),
        ):
            self.tree.tag_configure(name, background=color)
        self.tree.bind('<<TreeviewSelect>>', self.selection_changed)
        self.tree.bind('<Control-a>', lambda _: (self.select_all(), 'break')[1])
        self.tree.bind('<Double-1>', self.details)
        self.empty_files = ttk.Label(self.tree, style='Muted.TLabel', justify='center', padding=6)
        self.tree.bind('<Configure>', lambda e: self.empty_files.configure(wraplength=max(1, e.width - 32)), add='+')
        ttk.Label(parent, textvariable=self.summary, style='PaneMeta.TLabel', width=1, padding=(8, 4)).grid(
            row=4, column=0, sticky='ew')

        actions = ttk.Frame(parent, padding=(7, 4))
        actions.grid(row=5, column=0, sticky='ew')
        actions.columnconfigure(1, weight=1)
        ttk.Label(actions, text='Khi trùng tab').grid(row=0, column=0, padx=(0, 6))
        policy = ttk.Combobox(actions, textvariable=self.policy, values=list(POLICY_LABELS),
                              state='readonly', width=18, font=self.text_font)
        policy.grid(row=0, column=1, sticky='ew')
        self.controls.append(policy)
        upload = ttk.Frame(actions)
        upload.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(3, 0))
        self.upload_missing = self.btn(upload, '', lambda: self.start_upload(True), side='right', locked=False)
        self.upload_selected = self.btn(upload, '', lambda: self.start_upload(False), side='right', accent=True, locked=False)
        self.upload_hint = tk.StringVar()
        hint = ttk.Label(actions, textvariable=self.upload_hint, style='Muted.TLabel', width=1)
        hint.grid(row=2, column=0, columnspan=2, sticky='ew', pady=(2, 0))
        actions.bind('<Configure>', lambda e: hint.configure(wraplength=max(1, e.width - 14)))
        self.policy.trace_add('write', lambda *_: self.update_buttons())

    def focus_search(self, _event):
        if self.workspace_mode == 'sheets':
            self.choose_workspace_view('both')
        else:
            self.show_workspace()
        self.search_entry.focus_set()
        self.search_entry.select_range(0, 'end')
        return 'break'

    def make_sheets_pane(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, minsize=39)
        parent.rowconfigure(3, weight=1)
        header = ttk.Frame(parent, style='Sheets.PaneHeader.TFrame', padding=(8, 4))
        header.grid(row=0, column=0, sticky='ew')
        ttk.Label(header, text='Google Sheets', style='Sheets.PaneTitle.TLabel').pack(side='left')
        self.project_bar(header)
        ttk.Label(parent, textvariable=self.access_status, width=1, style='Sheets.PaneMeta.TLabel', padding=(8, 1)).grid(
            row=1, column=0, sticky='ew')
        settings = ttk.Frame(parent, padding=(7, 4))
        settings.grid(row=2, column=0, sticky='ew')
        self.remote_query = tk.StringVar()
        self.remote_count = tk.StringVar()
        tools = ttk.Frame(settings)
        tools.pack(fill='x')
        tools.columnconfigure(1, weight=1)
        ttk.Label(tools, text='Tìm tab').grid(row=0, column=0, padx=(0, 5))
        search = ttk.Entry(tools, textvariable=self.remote_query, width=1, font=self.text_font)
        search.grid(row=0, column=1, sticky='ew', padx=(0, 5))
        search.bind('<Return>', lambda _: self.filter_remote())
        ttk.Label(tools, textvariable=self.remote_count, style='Muted.TLabel').grid(row=0, column=2)
        self.sheet_names_button = self.btn(tools, 'Tên tab…', self.show_sheet_names, grid=(0, 3))
        self.utility_bar(tools, grid=(0, 4))

        scope_bar = ttk.Frame(parent, style='Sheets.PaneHeader.TFrame', padding=(7, 4))
        scope_bar.grid(row=4, column=0, sticky='ew')
        panel = self.manage_panel = ttk.Frame(parent, style='Card.TFrame', padding=(7, 4))
        self.manage_actions = ttk.Frame(panel)
        self.manage_bar(panel, scope_bar)
        self.stats = tk.StringVar(value='Chưa đếm dòng')
        ttk.Label(scope_bar, textvariable=self.stats, style='Sheets.PaneMeta.TLabel', width=1).pack(
            side='left', fill='x', expand=True)

        self.manage_toggle = self.btn(scope_bar, 'Quản lý tab…', self.toggle_sheet_management,
                                      side='right', locked=False)
        self.tab_swatches = {}
        self.remote_tree = self.table(parent, 3, [
            ('#0', 'Màu tab', 120), ('n', 'STT', 43), ('name', 'Tên tab', 181), ('state', 'Hiển thị', 74),
            ('rows', 'Số dòng', 69), ('gid', 'GID', 115), ('size', 'Kích thước lưới', 134)])
        self.remote_tree.tag_configure('alternate', background='#F3F8FB')
        self.remote_tree.tag_configure('hidden', background='#EEF2F5', foreground=MUTED)
        self.remote_query.trace_add('write', lambda *_: self.schedule_search(self.remote_tree, self.filter_remote))
        self.remote_tree.bind('<F2>', lambda _: self.rename_tab())
        self.remote_tree.bind('<Double-1>', self.open_remote_tab)
        self.remote_tree.bind('<Control-a>', lambda _: (self.remote_tree.selection_set(
            self.remote_tree.get_children()), 'break')[1])
        self.remote_tree.bind('<Control-c>', self.copy_selected_sheet_names)
        self.empty_remote = ttk.Label(self.remote_tree, style='Muted.TLabel', justify='center', padding=6)
        self.remote_tree.bind('<Configure>', lambda e: self.empty_remote.configure(
            wraplength=max(1, e.width - 32)), add='+')
        self.render_remote()

        actions = self.manage_actions
        for label, command in (
            ('Xuất báo cáo', self.export_manage_report), ('Chạy lại lỗi', self.retry_manage),
            ('Tiếp tục', self.resume_manage),
        ):
            self.manage_controls.append(self.btn(actions, label, command, side='right'))
        self.manage_controls.append(self.btn(actions, 'Xem trước', lambda: self.start_manage(True)))
        self.manage_controls.append(self.btn(actions, 'Thực thi…', lambda: self.start_manage(False), accent=True))

    def toggle_sheet_management(self):
        if self.manage_panel.winfo_manager():
            self.choose_workspace_view(self.view_before_management)
        else:
            self.view_before_management = self.workspace_mode
            self.show_workspace('sheets')
            self.manage_panel.grid(row=5, column=0, sticky='ew', padx=7, pady=(0, 5))
            self.manage_toggle.configure(text='Về bảng đối chiếu' if self.view_before_management == 'both'
                                         else 'Thu gọn quản lý')

    def manage_bar(self, parent, scope_bar):
        self.scope = tk.StringVar(value='Tab hồ sơ dạng số')
        self.mode = tk.StringVar(value='Chuẩn hóa form')
        self.widths = tk.StringVar(value=','.join(map(str, WIDTHS)))
        self.trim = tk.BooleanVar(value=False)
        self.template_name = tk.StringVar()
        self.fill_cell = tk.StringVar(value='E5')
        self.fill_text = tk.StringVar()
        self.clear_cell = tk.StringVar(value='G5')
        self.attachment_cell = tk.StringVar(value='H5')
        self.folio_cell = tk.StringVar(value='F5')
        self.symbol_cell = tk.StringVar(value='B5')
        self.date_cell = tk.StringVar(value='C5')
        self.duplicate_left = tk.StringVar(value='B')
        self.duplicate_right = tk.StringVar(value='D')
        self.duplicate_first_row = tk.StringVar(value='5')
        self.author_cell = tk.StringVar(value='E5')
        self.author_phrase = tk.StringVar()
        self.check_symbols = tk.BooleanVar(value=True)
        self.check_dates = tk.BooleanVar(value=True)
        self.check_folios = tk.BooleanVar(value=True)
        self.check_attachments = tk.BooleanVar(value=True)
        self.check_authors = tk.BooleanVar(value=False)
        self.check_duplicates = tk.BooleanVar(value=False)
        self.highlight_blank_codes = tk.BooleanVar(value=False)
        self.keep_khuyet = tk.BooleanVar(value=False)
        self.descending = tk.BooleanVar(value=False)

        bar = ttk.Frame(parent)
        bar.pack(fill='x')
        for row, label, variable, values in (
            (bar, 'Thao tác', self.mode, ('Chuẩn hóa form', 'Áp dụng form mẫu', AUDIT_CHECK,
                                         TAB_STATISTICS, 'Điền nội dung', 'Xóa nội dung cột',
                                         'Bỏ cố định', 'Sắp xếp tab')),
            (scope_bar, 'Phạm vi', self.scope, ('Tab hồ sơ dạng số', 'Tab đã chọn', 'Tất cả tab')),
        ):
            label_style = 'Sheets.PaneMeta.TLabel' if row is scope_bar else 'TLabel'
            ttk.Label(row, text=label, style=label_style).pack(side='left')
            select = ttk.Combobox(row, textvariable=variable, values=values, state='readonly',
                                  width=16 if row is scope_bar else 28, font=self.text_font)
            select.pack(side='left', padx=(5, 6))
            self.controls.append(select)
        self.tab_edit_actions = ttk.Frame(bar)
        self.manage_controls.append(self.btn(self.tab_edit_actions, 'Đổi tên tab…', self.rename_tab, side='right'))
        self.manage_controls.append(self.btn(self.tab_edit_actions, 'Xóa tab…', self.delete_remote_sheets, side='right'))

        form = ttk.Frame(parent)
        columns = ttk.Frame(parent)
        template = ttk.Frame(parent)
        fill = ttk.Frame(parent)
        clear = ttk.Frame(parent)
        audit = ttk.Frame(parent)
        statistics = ttk.Frame(parent)
        sort = ttk.Frame(parent)
        for row, label, variable, width in (
            (form, 'Rộng A:G (px)', self.widths, 26),
            (columns, 'Xóa từ cột', self.form_delete_from, 5),
            (columns, 'Ẩn từ cột', self.form_hide_from, 5),
            (template, 'Tên tab mẫu', self.template_name, 23),
            (fill, 'Ô bắt đầu', self.fill_cell, 8),
            (fill, 'Nội dung điền', self.fill_text, 28),
            (clear, 'Ô bắt đầu', self.clear_cell, 8),
        ):
            ttk.Label(row, text=label).pack(side='left')
            entry = ttk.Entry(row, textvariable=variable, width=width, font=self.text_font)
            entry.pack(side='left', padx=(6, 12), fill='x', expand=variable is self.fill_text)
            self.controls.append(entry)
        ttk.Label(columns, text='Để trống để bỏ qua', style='Muted.TLabel').pack(side='left')

        audit_r1 = ttk.Frame(audit)
        audit_r2 = ttk.Frame(audit)
        audit_r3 = ttk.Frame(audit)
        for row in (audit_r1, audit_r2, audit_r3):
            row.pack(fill='x', pady=(2, 0))
        for row, label, var, fields in (
            (audit_r1, 'Số, ký hiệu', self.check_symbols, [('Ô', self.symbol_cell, 5)]),
            (audit_r1, 'Ngày tháng', self.check_dates, [('Ô', self.date_cell, 5)]),
            (audit_r1, 'Số tờ', self.check_folios, [('Ô', self.folio_cell, 5)]),
            (audit_r2, 'Mã kèm theo', self.check_attachments, [('Ô', self.attachment_cell, 5)]),
            (audit_r2, 'Tác giả khác xã', self.check_authors, [('Ô', self.author_cell, 5), ('Cụm từ', self.author_phrase, 16)]),
            (audit_r3, 'Trùng thừa', self.check_duplicates, [('Cột', self.duplicate_left, 4), ('&', self.duplicate_right, 4), ('Từ hàng', self.duplicate_first_row, 5)]),
        ):
            check = ttk.Checkbutton(row, text=label, variable=var)
            check.pack(side='left', padx=(0, 4))
            self.controls.append(check)
            for field_label, field_var, width in fields:
                ttk.Label(row, text=field_label).pack(side='left')
                entry = ttk.Entry(row, textvariable=field_var, width=width, font=self.text_font)
                entry.pack(side='left', padx=(3, 8))
                self.controls.append(entry)
            if var is self.check_attachments:
                blank_chk = ttk.Checkbutton(row, text='Tô đỏ ô trống', variable=self.highlight_blank_codes)
                blank_chk.pack(side='left', padx=(0, 12))
                self.controls.append(blank_chk)
        self.read_controls.append(self.btn(audit_r3, 'Xuất lỗi Excel…',
                                           lambda: self.export_check_errors('Xuất báo cáo kiểm tra tổng quát', 'kiem_tra_tong_quat.xlsx'),
                                           side='right'))
        self.read_controls.append(self.btn(statistics, 'Xem thống kê', self.show_tab_statistics, accent=True))
        for row, label, variable in (
            (form, 'Cắt hàng trống cuối tab', self.trim),
            (clear, 'Giữ ô bắt đầu bằng “khuyết”', self.keep_khuyet),
            (sort, 'Sắp xếp giảm dần', self.descending),
        ):
            check = ttk.Checkbutton(row, text=label, variable=variable)
            check.pack(side='left', padx=(0, 10))
            self.controls.append(check)
        self.manage_options = (
            (form, ('Chuẩn hóa form', 'Áp dụng form mẫu')),
            (columns, ('Chuẩn hóa form', 'Áp dụng form mẫu')),
            (template, ('Áp dụng form mẫu',)),
            (fill, ('Điền nội dung',)),
            (clear, ('Xóa nội dung cột',)),
            (audit, (AUDIT_CHECK,)),
            (statistics, (TAB_STATISTICS,)),
            (sort, ('Sắp xếp tab',)),
        )
        self.mode.trace_add('write', self.show_manage_options)
        self.show_manage_options()

    def show_manage_options(self, *_):
        if self.mode.get() == TAB_STATISTICS:
            self.manage_actions.pack_forget()
            self.tab_edit_actions.pack_forget()
        else:
            self.manage_actions.pack(side='bottom', fill='x', pady=(4, 0))
            self.tab_edit_actions.pack(side='right')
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
        mode = {'Chuẩn hóa form': 'form', 'Áp dụng form mẫu': 'form', 'Điền nội dung': 'fill',
                'Xóa nội dung cột': 'clear', 'Bỏ cố định': 'unfreeze',
                'Sắp xếp tab': 'sort', AUDIT_CHECK: 'audit'}[self.mode.get()]
        scope=self.scope.get(); tabs=sorted(self.remote.values(),key=lambda p:p.get('index',0)); selected=set(self.remote_tree.selection())
        ids=[p['sheetId'] for p in tabs_in_scope(tabs, scope, selected) if p['title'] != REPORT]
        if not ids: raise ValueError('Không có tab phù hợp.')
        options={'batch':100,'descending':self.descending.get(),'records_only':scope=='Tab hồ sơ dạng số','trim':self.trim.get()}
        if mode=='form':
            w=[int(x.strip()) for x in self.widths.get().split(',')]
            if len(w)!=7 or any(not 20<=x<=2000 for x in w): raise ValueError('Nhập 7 độ rộng từ 20 đến 2000 px.')
            options['widths']=w
            columns = {'delete_from': self.form_delete_from.get(), 'hide_from': self.form_hide_from.get()}
            options['delete_from'], options['hide_from'] = form_columns(columns)
            if self.mode.get()=='Áp dụng form mẫu':
                template=next((p for p in tabs if p['title']==self.template_name.get().strip()),None)
                if not template: raise ValueError('Không tìm thấy tab mẫu.')
                options['template']=template['sheetId']; ids=[i for i in ids if i!=template['sheetId']]
        if mode=='fill':
            parse_cell(self.fill_cell.get())
            if not self.fill_text.get().strip(): raise ValueError('Nội dung không được trống.')
            options.update(cell=self.fill_cell.get().strip(),text=self.fill_text.get())
        if mode == 'clear':
            address = self.clear_cell.get().strip().upper()
            parse_cell(address)
            options['cell'] = address.replace('$', '')
            options['keep_khuyet'] = self.keep_khuyet.get()
        if mode == 'audit':
            checks = {}
            for key, enabled, cell_var in (
                ('symbols', self.check_symbols, self.symbol_cell),
                ('dates', self.check_dates, self.date_cell),
                ('folios', self.check_folios, self.folio_cell),
                ('attachment_codes', self.check_attachments, self.attachment_cell),
                ('authors', self.check_authors, self.author_cell),
            ):
                if not enabled.get():
                    continue
                address = cell_var.get().strip().upper()
                parse_cell(address)
                entry = {'cell': address.replace('$', '')}
                if key == 'attachment_codes':
                    entry['highlight_blanks'] = self.highlight_blank_codes.get()
                elif key == 'authors':
                    entry['phrase'] = self.author_phrase.get().strip()
                    if not entry['phrase']:
                        raise ValueError('Nhập tên xã hoặc cụm từ cần tìm.')
                checks[key] = entry
            if self.check_duplicates.get():
                columns = [var.get().strip().upper() for var in (self.duplicate_left, self.duplicate_right)]
                if not all(re.fullmatch('[A-Z]{1,3}', col) for col in columns) or columns[0] == columns[1]:
                    raise ValueError('Nhập hai cột khác nhau từ A đến ZZZ, ví dụ B và D.')
                row = self.duplicate_first_row.get().strip()
                if not re.fullmatch('[1-9][0-9]{0,7}', row) or int(row) > 10000000:
                    raise ValueError('Hàng bắt đầu phải là số nguyên từ 1 đến 10000000.')
                checks['duplicates'] = {'columns': columns, 'first_row': int(row)}
            if not checks:
                raise ValueError('Chọn ít nhất một mục kiểm tra.')
            options['checks'] = checks
        if not ids: raise ValueError('Không có tab đích.')
        return dict(sid=self.sid,account=self.account,mode=mode,options=options,ids=ids,index=0,pending=[],results={})

    @staticmethod
    def manage_confirmation(job):
        options = job['options']
        if job['mode'] == 'fill':
            return f'\nGHI ĐÈ cả giá trị và công thức từ {options["cell"]} trở xuống.'
        if job['mode'] == 'audit':
            checks = options.get('checks', {})
            lines = []
            if 'symbols' in checks:
                lines.append(f'Kiểm tra số, ký hiệu từ {checks["symbols"]["cell"]} (tô đỏ 2 ô lỗi).')
            if 'dates' in checks:
                lines.append(f'Kiểm tra và chuẩn hóa ngày tháng từ {checks["dates"]["cell"]} (tô đỏ ô lỗi).')
            if 'folios' in checks:
                lines.append(f'Kiểm tra và chuẩn hóa số tờ từ {checks["folios"]["cell"]} (tô đỏ ô lỗi).')
            if 'attachment_codes' in checks:
                note = f'Chuẩn hóa mã kèm theo từ {checks["attachment_codes"]["cell"]}'
                if checks['attachment_codes'].get('highlight_blanks'):
                    note += ' và tô đỏ ô trống'
                lines.append(note + '.')
            if 'authors' in checks:
                lines.append(f'Kiểm tra tác giả từ {checks["authors"]["cell"]} (thiếu “{checks["authors"]["phrase"]}”).')
            if 'duplicates' in checks:
                left, right = checks['duplicates']['columns']
                lines.append(f'Đối chiếu trùng thừa cột {left} & {right} từ hàng {checks["duplicates"]["first_row"]}.')
            lines.append('Xuất báo cáo Excel tổng hợp lỗi.')
            return '\n' + '\n'.join(lines)
        if job['mode'] == 'clear':
            note = f'\nXÓA giá trị và công thức từ {options["cell"]} trở xuống.'
            if options.get('keep_khuyet'):
                note += '\nGiữ các ô bắt đầu bằng “khuyết”.'
            return note
        if job['mode'] != 'form':
            return ''
        delete_from, hide_from = form_columns(options)
        lines = ['Ghi lại 3 dòng tiêu đề, STT, khoảng số tờ và định dạng.']
        if options.get('template') is None:
            lines.append('Đặt toàn bộ chữ trong mỗi tab thành màu đen.')
        if delete_from:
            lines.append(f'XÓA cột từ {delete_from} trở đi, gồm cả dữ liệu và công thức.')
        if hide_from:
            lines.append(f'Ẩn các cột còn lại từ {hide_from} trở đi.')
        if options.get('trim'):
            lines.append('Cắt hàng đuôi trống.')
        return '\n' + '\n'.join(lines)

    def start_manage(self,preview):
        if self.mode.get() == TAB_STATISTICS:
            return self.show_tab_statistics()
        if self.busy or not self.editable or not self.sid: return
        try:
            job=self.new_job(); path=self.job_path()
            if not preview and path.exists():
                old=json.loads(path.read_text(encoding='utf-8'))
                if old.get('pending'): raise ValueError('Checkpoint có ghi chưa xác nhận. Kiểm tra Google Sheets và lưu trữ file checkpoint thủ công trước khi chạy lượt mới: '+str(path))
                if old['index']<len(old['ids']) and not messagebox.askyesno('Lượt chưa hoàn tất','Bỏ tiến độ cũ và tạo lượt mới?'): return
            report_path = None
            if not preview:
                note = self.manage_confirmation(job)
                if not messagebox.askyesno('Xác nhận',f'{self.mode.get()} — {len(job["ids"])} tab\nTrang tính: {self.sid}{note}\nNên sao lưu trước. Tiếp tục?'): return
                if job['mode'] == 'audit':
                    report_path = filedialog.asksaveasfilename(parent=self, title=self.mode.get(),
                                                               defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')],
                                                               initialfile='kiem_tra_tong_quat.xlsx')
                    if not report_path:
                        return
            self.run_manage(job, preview, report_path=report_path)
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
            note = self.manage_confirmation(job)
            if messagebox.askyesno('Tiếp tục',f'Tiếp tục {job["mode"]}: {job["index"]}/{len(job["ids"])} tab?{note}'): self.run_manage(job,False)
        except Exception as e: messagebox.showerror('Tiếp tục',str(e))

    def retry_manage(self):
        try:
            job=self.saved_job()
            if job['index']<len(job['ids']): raise ValueError('Hãy tiếp tục lượt đang dở trước.')
            ids=[int(i) for i,r in job['results'].items() if r['status']=='LỖI']
            if not ids: raise ValueError('Không có tab lỗi cần chạy lại.')
            job.update(ids=ids,index=0,results={},pending=[])
            note = self.manage_confirmation(job)
            if messagebox.askyesno('Chạy lại',f'Chạy lại {len(ids)} tab lỗi?{note}'): self.run_manage(job,False)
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

    def run_content_check(self, *, highlight):
        if self.busy or not self.sid or (highlight and not self.editable):
            return
        title = self.mode.get()
        authors = title == AUTHOR_CHECK
        dest = None
        try:
            job = self.new_job()
            options = job['options']
            if highlight:
                if authors:
                    note = (f'Từ {options["cell"]}, tô đỏ các ô thiếu cụm từ “{options["phrase"]}” '
                            f'trong {len(job["ids"])} tab và xuất báo cáo Excel?')
                else:
                    left, right = options['columns']
                    note = (f'Đối chiếu cột {left} và {right} từ hàng {options["first_row"]} trong '
                            f'{len(job["ids"])} tab. Tô nền đỏ toàn bộ các dòng trùng, kể cả dòng đầu mỗi nhóm?')
                if not messagebox.askyesno(title, note, parent=self):
                    return
            if authors or not highlight:
                dest = filedialog.asksaveasfilename(parent=self, title=title,
                                                    defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')],
                                                    initialfile='tac_gia_khac_xa.xlsx' if authors else 'bao_cao_trung_thua.xlsx')
                if not dest:
                    return
        except Exception as exc:
            messagebox.showerror(title, str(exc), parent=self)
            return

        service = self.service
        def work():
            if highlight:
                _, _, editable, reason = service.access(job['sid'])
                if not editable:
                    raise PermissionError(reason)
            runner = SheetRunner(service, job['sid'], self.stop, self.log,
                                 lambda n, total, msg: self.events.put(('progress', (n, total, msg))))
            rows_by_tab = {}
            column = None
            try:
                if authors:
                    issues, skipped = runner.find_author_issues(job['ids'], options['cell'], options['phrase'])
                    write_cell_issue_report(dest, job['sid'], 'Tác giả khác xã', issues, skipped)
                    if highlight:
                        _, column = parse_cell(options['cell'])
                        for gid, _, address, _, _ in issues:
                            row, _ = parse_cell(address)
                            rows_by_tab.setdefault(gid, []).append(row + 1)
                    total, unit = len(issues), 'ô'
                    msg = f'{total} ô thiếu cụm từ “{options["phrase"]}”.'
                else:
                    groups, skipped = runner.find_duplicates(job['ids'], options['columns'], options['first_row'])
                    if highlight:
                        for group in groups:
                            for gid, _, row, _, _ in group:
                                rows_by_tab.setdefault(gid, []).append(row)
                    else:
                        write_duplicate_report(dest, job['sid'], options['columns'], groups, skipped)
                    total, unit = sum(map(len, groups)), 'dòng'
                    msg = f'{len(groups)} nhóm trùng, {total} dòng.'
            except Stopped:
                return 'Đã dừng kiểm tra.'
            if dest:
                msg += f' Đã lưu báo cáo tại {dest}.'
            if highlight:
                written = runner.highlight_rows(rows_by_tab, column)
                if written < total:
                    msg += f' Đã dừng sau khi tô đỏ {written}/{total} {unit}.'
                else:
                    msg += f' Đã tô đỏ {written} {unit}.'
            if skipped:
                msg += f'\nCó {len(skipped)} tab chưa kiểm tra.'
                for name, reason in skipped:
                    self.log(f'Bỏ qua {name}: {reason}')
            return msg

        def done(msg):
            self.add_log(msg)
            self.progress_text.set(msg)
            messagebox.showinfo(title, msg, parent=self)
        self.launch(work, done, 'Đang kiểm tra…', upload=True)

    def export_check_errors(self, title, initialfile):
        if self.busy or not self.sid:
            return
        try:
            job = self.new_job()
            dest = filedialog.asksaveasfilename(parent=self, title=title,
                                                defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')],
                                                initialfile=initialfile)
            if dest:
                self.run_manage(job, preview=True, report_path=dest)
        except Exception as exc:
            messagebox.showerror(title, str(exc), parent=self)

    def export_folio_errors(self):
        self.export_check_errors('Xuất lỗi số tờ', 'loi_so_to.xlsx')

    def run_manage(self,job,preview,report_path=None):
        sid=self.sid; service=self.service; path=self.job_path()
        self.notebook.select(self.logs_tab)
        if not preview:
            self.editable = False
        def work():
            access=service.access(sid)
            if not preview and not access[2]: raise PermissionError(access[3])
            runner=SheetRunner(service,sid,self.stop,self.log,lambda n,total,msg:self.events.put(('progress',(n,total,msg))))
            result=runner.run(job,path,preview)
            if report_path and result['index'] == len(result['ids']):
                if result['mode'] == 'audit':
                    write_audit_job_report(report_path, result)
                elif result['mode'] == 'folios':
                    write_folio_report(report_path, result)
                else:
                    title = {'symbols': 'Lỗi số, ký hiệu', 'dates': 'Lỗi ngày tháng'}.get(result['mode'], 'Lỗi dữ liệu')
                    write_issue_report(report_path, result, title)
            if preview:
                return result, access
            return result,service.access(sid)
        def done(value):
            result,access=value; self.apply_access(sid,access); self.reclassify(True)
            counts=Counter(r['status'] for r in result['results'].values())
            msg=('Xem trước — không ghi API' if preview else 'Kết quả')+f': {result["index"]}/{len(result["ids"])} tab | '+', '.join(f'{k}: {v}' for k,v in counts.items())
            if report_path:
                msg += ('\nĐã xuất báo cáo ' + str(report_path) if result['index'] == len(result['ids'])
                        else '\nĐã dừng trước khi xuất báo cáo.')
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

    def btn(self,parent,text,cmd,grid=None,side=None,accent=False,locked=True):
        b=ttk.Button(parent,text=text,command=cmd,style='Accent.TButton' if accent else 'TButton')
        if grid: b.grid(row=grid[0],column=grid[1],padx=3,pady=2,sticky='ew')
        else: b.pack(side=side or 'left',padx=3,pady=2)
        if locked: self.controls.append(b)
        return b

    def action_menu(self, parent, label, side='left', grid=None, locked=True):
        button = ttk.Menubutton(parent, text=label, width=0)
        menu = tk.Menu(button, tearoff=False)
        button.configure(menu=menu)
        if grid:
            button.grid(row=grid[0], column=grid[1], padx=3, pady=2, sticky='ew')
        else:
            button.pack(side=side, padx=3, pady=2)
        if locked:
            self.controls.append(button)
        return button, menu

    def table(self, parent, row, columns, selectmode='extended'):
        frame = ttk.Frame(parent)
        frame.grid(row=row, column=0, sticky='nsew')
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        tree_column = columns[0][0] == '#0'
        tree = ttk.Treeview(frame, columns=[name for name, _, _ in columns if name != '#0'],
                            show='tree headings' if tree_column else 'headings',
                            selectmode=selectmode, height=4)
        measurements = []
        for name, label, width in columns:
            fixed = name in ('#0', 'n', 'gid', 'status', 'state', 'rows')
            anchor = 'center' if name in ('n', 'gid', 'state', 'rows') else 'w'
            minimum = width if fixed else 75
            tree.heading(name, text=label, anchor=anchor)
            tree.column(name, width=width, minwidth=minimum, stretch=not fixed, anchor=anchor)
            measurements.append((name, width, minimum))
        self.table_columns[tree] = measurements
        self.table_rows[tree] = TableRows(tree, tree_column)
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
                      form_delete_from=self.form_delete_from.get().strip().upper(),
                      form_hide_from=self.form_hide_from.get().strip().upper(),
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
        self.status_light.configure(style='Busy.TLabel' if self.busy else 'Ready.TLabel')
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
                hint = 'Mở Tài khoản… để đăng nhập và tải tệp lên.'
            elif not self.link.get().strip():
                hint = 'Bấm Google Sheets… để chọn trang tính đích.'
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
        can_list_names = not self.busy and self.service and self.link.get().strip()
        self.sheet_names_button.configure(state='normal' if can_list_names else 'disabled')
        self.update_project_buttons()

    def choose_credentials(self, parent=None):
        p = filedialog.askopenfilename(parent=parent or self, title='Chọn tệp OAuth JSON',
                                       filetypes=[('OAuth JSON', '*.json')])
        if p: self.credentials.set(p)
    def choose_folder(self):
        p = filedialog.askdirectory(parent=self, title='Chọn thư mục chứa tệp Excel',
                                    initialdir=self.folder.get() or str(Path.home()))
        if p: self.folder.set(p)
    def open_sheet(self, link=None):
        try:
            sid = spreadsheet_id(self.link.get() if link is None else link)
            webbrowser.open(f'https://docs.google.com/spreadsheets/d/{sid}/edit')
        except (ValueError, OSError, webbrowser.Error) as exc:
            messagebox.showerror('Link', str(exc), parent=self)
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
                if self.workspace_mode == 'sheets':
                    self.choose_workspace_view('both')
                else:
                    self.show_workspace()
        self.launch(work,done,'Đang quét Excel và đối chiếu…')
    def reclassify(self, online):
        self.entries_online = online
        classify(self.entries, self.remote, online)
        self.render_files()

    def render_files(self):
        rows = {}
        self.file_index = {}
        self.file_stats = Counter()
        for i, entry in enumerate(self.entries):
            iid = str(i)
            targets = ', '.join(target for _, target in entry.targets)
            self.file_stats[entry.status] += 1
            self.file_index[iid] = (entry.status, f'{entry.path} {targets} {entry.detail}'.casefold())
            values = (i + 1, entry.path.name, entry.status, targets, entry.detail)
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
            elif self.folder.get().strip():
                text = 'Bấm Quét và đối chiếu để đọc các tệp Excel.'
            else:
                text = 'Chọn thư mục Excel để bắt đầu.'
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
    def tab_swatch(self, color):
        if color not in self.tab_swatches:
            swatch = tk.PhotoImage(master=self, width=14, height=14)
            swatch.put('#79888A', to=(0, 0, 14, 14))
            swatch.put(color, to=(1, 1, 13, 13))
            self.tab_swatches[color] = swatch
            self.remote_tree.tag_configure(color, image=swatch)
        return self.tab_swatches[color]

    def render_remote(self):
        tabs = sorted(self.remote.values(), key=lambda tab: tab.get('index', 0))
        counts = self.project.data['counts'] if self.project and self.project.root.name == self.sid else {}
        rows = {}
        self.remote_index = {}
        for n, tab in enumerate(tabs, 1):
            gid = str(tab['sheetId'])
            grid = tab.get('gridProperties', {})
            size = f'{grid.get("rowCount", "?")} × {grid.get("columnCount", "?")}'
            self.remote_index[gid] = tab['title'].casefold()
            hidden = tab.get('hidden', False)
            color = tab_color(tab)
            values = (tab_color_label(color), n, tab['title'], 'Ẩn' if hidden else 'Có', counts.get(gid, '—'), gid, size)
            tags = ('hidden',) if hidden else ('alternate',) if n % 2 == 0 else ()
            if color and color.startswith('#'):
                self.tab_swatch(color)
                tags += (color,)
            rows[gid] = (values, tags)
        self.table_rows[self.remote_tree].replace(rows)
        self.filter_remote()

    def filter_remote(self):
        self.cancel_view(self.filter_remote)
        query = self.remote_query.get().strip().casefold()
        table = self.table_rows[self.remote_tree]
        table.show(iid for iid, name in self.remote_index.items() if not query or query in name)
        self.remote_count.set(f'{len(table.visible)}/{len(self.remote_index)} tab')
        if table.visible:
            self.empty_remote.place_forget()
        else:
            message = ('Không tìm thấy tab.' if self.remote_index
                       else 'Bấm Google Sheets… để nhập link và kết nối.')
            self.empty_remote.configure(text=message)
            self.empty_remote.place(relx=0.5, rely=0.56, anchor='center')

    def copy_selected_sheet_names(self, _event):
        tree = self.remote_tree
        selected = set(tree.selection())
        titles = [str(tree.set(iid, 'name')) for iid in tree.get_children() if iid in selected]
        if titles:
            self.clipboard_clear()
            self.clipboard_append(f'{", ".join(titles)}\nTổng: {len(titles)} file')
        return 'break'

    def show_tab_statistics(self):
        if self.busy or not self.service or not self.sid:
            return
        sid, service = self.sid, self.service
        scope = self.scope.get()
        selected = set(self.remote_tree.selection())

        def done(access):
            if self.sid != sid:
                return
            if self.apply_access(sid, access):
                self.reclassify(True)
            self.open_tab_statistics(access[0], scope, tabs_in_scope(self.remote.values(), scope, selected))

        self.launch(lambda: service.access(sid), done, 'Đang đọc màu và tên tab…')

    def open_tab_statistics(self, name, scope, tabs):
        colors, last, missing = tab_statistics(tabs)
        dialog = tk.Toplevel(self)
        dialog.title(f'{TAB_STATISTICS} — {name}')
        dialog.transient(self)
        dialog.geometry('570x390')
        dialog.bind('<Escape>', lambda _: dialog.destroy())
        panel = ttk.Frame(dialog, padding=12)
        panel.pack(fill='both', expand=True)
        ttk.Label(panel, text=f'{scope} · {len(tabs)} sheet', font=self.bold_font).pack(anchor='w', pady=(0, 8))
        ttk.Button(panel, text='Đóng', command=dialog.destroy).pack(side='bottom', anchor='e', pady=(8, 0))
        body = tk.Text(panel, wrap='word', font=self.text_font, width=1, height=1, padx=8, pady=6)
        scroll = ttk.Scrollbar(panel, orient='vertical', command=body.yview)
        body.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        body.pack(fill='both', expand=True)
        body.tag_configure('heading', font=self.bold_font)
        body.insert('end', 'Thống kê theo màu tab\n', 'heading')
        for color in sorted(c for c in colors if c is not None):
            label = tab_color_label(color)
            if color.startswith('#'):
                body.image_create('end', image=self.tab_swatch(color), padx=3)
                if label != color:
                    label += f' ({color})'
            body.insert('end', f' {colors[color]} sheet màu {label}\n')
        body.insert('end', f'{colors[None]} sheet không màu\n\n')
        body.insert('end', 'Số hồ sơ còn thiếu\n', 'heading')
        if not last:
            body.insert('end', 'Không có tên tab dạng a hoặc a-b với số hồ sơ từ 1 trở lên.')
        elif not missing:
            body.insert('end', f'Đủ số hồ sơ từ 1 đến {last}.')
        else:
            count = sum(end - start + 1 for start, end in missing)
            body.insert('end', f'Thiếu {count} số hồ sơ trong dãy từ 1 đến {last}\n')
            body.insert('end', ', '.join(str(a) if a == b else f'{a}–{b}' for a, b in missing))
        body.configure(state='disabled')
        dialog.grab_set()

    def show_sheet_names(self):
        if self.busy or not self.service:
            return
        try:
            sid = spreadsheet_id(self.link.get())
        except ValueError as exc:
            messagebox.showerror('Tên tab', str(exc), parent=self)
            return
        service = self.service
        self.launch(lambda: service.metadata(sid), self.open_sheet_names, 'Đang lấy tên các tab…')

    def open_sheet_names(self, result):
        name, tabs = result
        titles = [tab['title'] for tab in sorted(tabs.values(), key=lambda tab: tab.get('index', 0))]
        if not titles:
            messagebox.showinfo('Tên tab', 'Trang tính không có tab nào.', parent=self)
            return

        dialog = tk.Toplevel(self)
        dialog.title(f'Tên tab — {name}')
        dialog.geometry('620x340')
        dialog.minsize(380, 230)
        dialog.transient(self)
        dialog.bind('<Escape>', lambda _: dialog.destroy())
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill='both', expand=True)
        options = ttk.Frame(frame)
        options.pack(fill='x', pady=(0, 8))

        separator = tk.StringVar(dialog, value=', ')
        status = tk.StringVar(dialog)
        body = ttk.Frame(frame)
        body.pack(fill='both', expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        preview = tk.Text(body, wrap='none', font=self.text_font, width=1, height=1, state='disabled')
        vertical = ttk.Scrollbar(body, orient='vertical', command=preview.yview)
        horizontal = ttk.Scrollbar(body, orient='horizontal', command=preview.xview)
        preview.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        preview.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')

        def output():
            return f'{separator.get().join(titles)}\nTổng {len(titles)} file'

        def update_preview():
            preview.configure(state='normal')
            preview.delete('1.0', 'end')
            preview.insert('1.0', output())
            preview.configure(state='disabled')
            status.set('')

        def copy():
            self.clipboard_clear()
            self.clipboard_append(output())
            status.set('Đã sao chép danh sách.')

        def save():
            path = filedialog.asksaveasfilename(parent=dialog, defaultextension='.txt',
                                               initialfile='ten_tab.txt', filetypes=[('Tệp văn bản', '*.txt')])
            if not path:
                return
            try:
                Path(path).write_text(output(), encoding='utf-8', newline='\n')
            except OSError as exc:
                messagebox.showerror('Xuất TXT', str(exc), parent=dialog)
            else:
                status.set('Đã lưu tệp TXT.')

        for label, value in (('Liệt kê một dòng', ', '), ('Liệt kê theo hàng', '\n')):
            ttk.Radiobutton(options, text=label, variable=separator, value=value,
                            command=update_preview).pack(side='left', padx=(0, 12))
        actions = ttk.Frame(frame)
        actions.pack(fill='x', pady=(8, 0))
        ttk.Button(actions, text='Sao chép', command=copy).pack(side='left')
        ttk.Button(actions, text='Xuất TXT…', command=save).pack(side='left', padx=6)
        ttk.Button(actions, text='Đóng', command=dialog.destroy).pack(side='right')
        ttk.Label(frame, textvariable=status, style='Muted.TLabel').pack(anchor='w')
        update_preview()
        dialog.grab_set()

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
        sid=self.sid; service=self.service
        def work():
            try:
                service.delete_sheets(sid,tabs)
            except Exception as exc:
                self.log('Xóa sheet chưa hoàn tất: '+str(exc))
            else:
                self.log(f'Đã xóa {len(tabs)} sheet: '+', '.join(p['title'] for p in tabs))
            try:
                return service.access(sid)
            except Exception as exc:
                self.log('Không cập nhật được danh sách sau khi xóa: ' + str(exc))
                return None
        def done(access):
            if access:
                self.apply_access(sid, access)
                self.reclassify(True)
            else:
                self.mark_sync_error()
                self.render_files()
        self.launch(work,done,'Đang xóa sheet…')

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
        sid=self.sid; service=self.service; self.editable=False
        def work():
            ok=skip=errors=processed=0; total=len(chosen)
            for i,e in enumerate(chosen):
                if self.stop.is_set(): break
                self.events.put(('progress',(i,total,f'{i+1}/{total}: {e.path.name}'))); self.log(f'[{i+1}/{total}] {e.path.name}')
                try:
                    a,b,c=service.upload(sid,e,policy,self.log); ok+=a; skip+=b; errors+=bool(c)
                    if c: self.log('  Có lỗi/cảnh báo; kiểm tra trước khi chạy lại.')
                except Exception as exc: errors+=1; self.log('  ! '+str(exc))
                processed+=1; self.events.put(('progress',(processed,total,f'Đã xử lý {processed}/{total} file')))
            try: access=service.access(sid); err=None
            except Exception as exc: access=None; err=str(exc)
            return ok,skip,errors,processed,total,access,err
        def done(result):
            ok,skip,errors,processed,total,access,err=result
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
