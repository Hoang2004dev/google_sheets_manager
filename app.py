from __future__ import annotations
import csv
import json
import os
import queue
import threading
import tkinter as tk
import webbrowser
from datetime import datetime
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog
from sheet_ops import WIDTHS, record_name, parse_cell, REPORT
from sheet_runner import SheetRunner
from core import scan, classify, spreadsheet_id, natural
from google_service import login

DATA = Path(os.environ.get('LOCALAPPDATA', Path.home() / '.local' / 'share')) / 'ExcelSheetsManager'
DATA.mkdir(parents=True, exist_ok=True)
TOKEN = DATA / 'token.json'
CONFIG = DATA / 'config.json'
LOG = DATA / 'activity.log'
FILTERS = ['Tất cả', 'Chưa có', 'Đã có', 'Có một phần', 'Trùng nội bộ', 'Lỗi file', 'Chưa đối chiếu']
POLICY_LABELS = {'Bỏ qua tab đã có (an toàn)': 'skip', 'Tạo tab tên mới nếu trùng': 'rename', 'Thay thế, giữ tab cũ làm bản sao': 'backup'}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Excel → Google Sheets Manager 2.1')
        self.geometry('1250x800'); self.minsize(1000, 650)
        self.configure(bg='#edf2f6')
        self.service = None; self.remote = {}; self.entries = []; self.sid = None; self.editable = False
        self.scan_state = None; self.selected = set(); self.busy = False; self.events = queue.Queue(); self.stop = threading.Event()
        self.controls = []; self.write_controls = []; self.manage_controls = []; self.account = ''
        try: cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
        except Exception: cfg = {}
        self.link = tk.StringVar(value=cfg.get('link', '')); self.folder = tk.StringVar(value=cfg.get('folder', ''))
        self.credentials = tk.StringVar(value=cfg.get('credentials', '')); self.recursive = tk.BooleanVar(value=cfg.get('recursive', False))
        self.all_tabs = tk.BooleanVar(value=cfg.get('all_tabs', False)); self.filter = tk.StringVar(value='Tất cả')
        self.query = tk.StringVar(); self.policy = tk.StringVar(value=next(iter(POLICY_LABELS)))
        self.auth_status = tk.StringVar(value='Chưa đăng nhập'); self.access_status = tk.StringVar(value='Chưa kiểm tra quyền')
        self.summary = tk.StringVar(value='Chưa quét thư mục'); self.progress_text = tk.StringVar(value='Sẵn sàng')
        self.make_ui(); self.after(80, self.poll); self.protocol('WM_DELETE_WINDOW', self.close)
        self.query.trace_add('write', lambda *_: self.render_files())
        self.filter.trace_add('write', lambda *_: self.render_files())
        for var in (self.link, self.folder, self.recursive, self.all_tabs, self.credentials):
            var.trace_add('write', lambda *_: self.invalidate())

    def make_ui(self):
        style = ttk.Style(self); style.theme_use('clam')
        style.configure('.', font=('Segoe UI', 9), background='#edf2f6', foreground='#24384b')
        style.configure('TButton', padding=(7, 3)); style.configure('Accent.TButton', background='#277b79', foreground='white')
        style.map('Accent.TButton', background=[('active','#216866'), ('disabled','#a5b9bf')])
        style.configure('Treeview', rowheight=29, fieldbackground='white', background='white')
        style.configure('Treeview.Heading', font=('Segoe UI', 10, 'bold'), padding=7, background='#dce7ee')
        style.map('Treeview', background=[('selected','#c4e3ef')], foreground=[('selected','#13354b')])
        style.configure('Title.TLabel', font=('Segoe UI', 16, 'bold'))
        style.configure('Muted.TLabel', foreground='#536c7b')
        style.configure('TLabelframe', padding=4); style.configure('TLabelframe.Label', font=('Segoe UI', 10, 'bold'))
        outer = ttk.Frame(self, padding=8); outer.pack(fill='both', expand=True)
        ttk.Label(outer, text='Excel → Google Sheets', style='Title.TLabel').pack(anchor='w')
        top = ttk.LabelFrame(outer, text='1. Tài khoản và trang tính'); top.pack(fill='x')
        top.columnconfigure(1, weight=1)
        ttk.Label(top,text='OAuth JSON').grid(row=0,column=0, sticky='w', padx=(0,8))
        self.ent(top,self.credentials,0,1); self.btn(top,'Chọn JSON',self.choose_credentials,grid=(0,2))
        self.btn(top,'Đăng nhập / khôi phục',lambda:self.connect(False),grid=(0,3),accent=True)
        self.btn(top,'Đổi tài khoản',lambda:self.connect(True),grid=(0,4)); self.btn(top,'Đăng xuất',self.logout,grid=(0,5))
        ttk.Label(top,textvariable=self.auth_status,style='Muted.TLabel').grid(row=1,column=1,columnspan=5,sticky='w',pady=0)
        ttk.Label(top,text='Link Google Sheets').grid(row=2,column=0,sticky='w',padx=(0,8))
        self.ent(top,self.link,2,1); self.btn(top,'Kiểm tra quyền',self.check_access,grid=(2,2),accent=True)
        self.btn(top,'Mở trên web',self.open_sheet,grid=(2,3)); self.btn(top,'Hướng dẫn OAuth',lambda:webbrowser.open('https://developers.google.com/workspace/sheets/api/quickstart/python'),grid=(2,4))
        ttk.Label(top,textvariable=self.access_status,wraplength=1050).grid(row=3,column=1,columnspan=5,sticky='w',pady=0)
        f = ttk.LabelFrame(outer,text='2. Thư mục Excel'); f.pack(fill='x',pady=3); f.columnconfigure(1,weight=1)
        ttk.Label(f,text='Thư mục').grid(row=0,column=0,sticky='w',padx=(0,8)); self.ent(f,self.folder,0,1)
        self.btn(f,'Chọn thư mục',self.choose_folder,grid=(0,2)); self.btn(f,'Quét / đối chiếu',self.refresh,grid=(0,3),accent=True)
        for col, var, label in [(1,self.recursive,'Quét thư mục con'),(2,self.all_tabs,'Lấy tất cả tab hiển thị')]:
            c=ttk.Checkbutton(f,text=label,variable=var); c.grid(row=1,column=col,sticky='w',pady=3); self.controls.append(c)
        ttk.Label(outer,textvariable=self.summary,font=('Segoe UI',11,'bold')).pack(anchor='w',pady=(3,5))
        bottom=ttk.Frame(outer); bottom.pack(side='bottom',fill='x',pady=(5,0))
        self.stop_btn=self.btn(bottom,'Dừng',self.request_stop,side='right',locked=False); self.stop_btn.configure(state='disabled')
        self.progress=ttk.Progressbar(bottom,mode='determinate',length=180); self.progress.pack(side='right',padx=8)
        ttk.Label(bottom,textvariable=self.progress_text).pack(side='left',fill='x',expand=True)
        self.notebook=ttk.Notebook(outer); self.notebook.pack(fill='both',expand=True)
        files=ttk.Frame(self.notebook,padding=8); rem=ttk.Frame(self.notebook,padding=8); logs=ttk.Frame(self.notebook,padding=8)
        self.notebook.add(files,text='Danh sách Excel'); self.notebook.add(rem,text='Tab trên Google Sheets'); self.notebook.add(logs,text='Nhật ký')
        bar=ttk.Frame(files); bar.pack(fill='x',pady=(0,6))
        ttk.Label(bar,text='Lọc:').pack(side='left'); box=ttk.Combobox(bar,textvariable=self.filter,values=FILTERS,state='readonly',width=17); box.pack(side='left',padx=5)
        ttk.Label(bar,text='Tìm:').pack(side='left',padx=(10,0)); ttk.Entry(bar,textvariable=self.query,width=25).pack(side='left',padx=5)
        self.btn(bar,'Chọn tất cả đang lọc',self.select_all,side='right',locked=False); self.btn(bar,'Bỏ chọn',self.clear_selection,side='right',locked=False)
        actions=ttk.LabelFrame(files,text='Đẩy Excel lên Google Sheets'); actions.pack(fill='x',pady=(0,6))
        row=ttk.Frame(actions); row.pack(fill='x')
        self.upload_selected=self.btn(row,'Đẩy file đã chọn (0)',lambda:self.start_upload(False),side='left',accent=True)
        self.upload_missing=self.btn(row,'Đẩy tất cả chưa có',lambda:self.start_upload(True),side='left',accent=True)
        self.write_controls.extend([self.upload_selected,self.upload_missing])
        self.btn(row,'Xuất CSV',self.export_csv,side='right')
        row=ttk.Frame(actions); row.pack(fill='x')
        ttk.Label(row,text='Khi trùng:').pack(side='left'); p=ttk.Combobox(row,textvariable=self.policy,values=list(POLICY_LABELS),state='readonly',width=34); p.pack(side='left',padx=6); self.controls.append(p)
        self.upload_hint=tk.StringVar(value='Đăng nhập và quét / đối chiếu trước khi đẩy.')
        ttk.Label(row,textvariable=self.upload_hint,style='Muted.TLabel',wraplength=470).pack(side='left',fill='x',expand=True)
        actions.pack_configure(before=bar)
        self.policy.trace_add('write',lambda *_:self.update_buttons())
        self.tree=self.table(files, [('n','STT',55),('file','File Excel',250),('target','Tab đích',210),('status','Trạng thái',125),('detail','Chi tiết',310)], 'extended')
        for s,c in [('Chưa có','#e5f4ec'),('Đã có','#e9edf3'),('Có một phần','#fff0d8'),('Trùng nội bộ','#fbe0e0'),('Lỗi file','#fbe0e0'),('Chưa đối chiếu','#fff7e6')]: self.tree.tag_configure(s,background=c)
        self.tree.bind('<<TreeviewSelect>>',self.selection_changed); self.tree.bind('<Control-a>',lambda e:(self.select_all(),'break')[1]); self.tree.bind('<Double-1>',self.details)
        self.manage_bar(rem)
        self.remote_tree=self.table(rem,[('n','STT',65),('name','Tên tab',420),('gid','GID',150),('state','Hiển thị',100),('size','Kích thước lưới',150)],'extended')
        self.remote_tree.bind('<Double-1>',self.open_remote_tab)
        self.remote_tree.bind('<Control-a>',lambda e:(self.remote_tree.selection_set(self.remote_tree.get_children()),'break')[1])
        self.log_widget=tk.Text(logs,wrap='word',font=('Consolas',10),bg='white',fg='#253b4b',state='disabled'); self.log_widget.pack(fill='both',expand=True)
        self.btn(logs,'Mở thư mục nhật ký',self.open_data,side='right',locked=False)
        self.update_buttons()

    def manage_bar(self, parent):
        self.scope=tk.StringVar(value='Tab hồ sơ dạng số')
        self.mode=tk.StringVar(value='Chuẩn hóa form')
        self.widths=tk.StringVar(value=','.join(map(str,WIDTHS)))
        self.trim=tk.BooleanVar(value=False); self.delete_cols=tk.BooleanVar(value=False)
        self.template_name=tk.StringVar(); self.fill_cell=tk.StringVar(value='E5'); self.fill_text=tk.StringVar()
        self.descending=tk.BooleanVar(value=False)
        row=ttk.Frame(parent); row.pack(fill='x')
        ttk.Label(row,text='Thao tác:').pack(side='left')
        for var,values,width in [(self.mode,['Chuẩn hóa form','Áp dụng form mẫu','Điền nội dung','Kiểm tra lỗi','Bỏ cố định','Sắp xếp tab'],22),(self.scope,['Tab hồ sơ dạng số','Tab đã chọn','Tất cả tab'],20)]:
            b=ttk.Combobox(row,textvariable=var,values=values,state='readonly',width=width); b.pack(side='left',padx=4); self.controls.append(b)
        for label,cmd in [('Xem trước',lambda:self.start_manage(True)),('Thực thi',lambda:self.start_manage(False)),('Tiếp tục',self.resume_manage),('Chạy lại lỗi',self.retry_manage),('Báo cáo',self.export_manage_report)]:
            self.manage_controls.append(self.btn(row,label,cmd,side='left',accent=label=='Thực thi'))
        row=ttk.Frame(parent); row.pack(fill='x')
        ttk.Label(row,text='Rộng A:G (px)').pack(side='left'); e=ttk.Entry(row,textvariable=self.widths,width=29); e.pack(side='left',padx=4); self.controls.append(e)
        for label,var in [('Xóa H+',self.delete_cols),('Cắt đuôi trống',self.trim),('Sắp giảm dần',self.descending)]:
            b=ttk.Checkbutton(row,text=label,variable=var); b.pack(side='left',padx=4); self.controls.append(b)
        row=ttk.Frame(parent); row.pack(fill='x',pady=(0,5))
        for label,var,width in [('Tên tab mẫu',self.template_name,16),('Ô điền',self.fill_cell,8),('Nội dung',self.fill_text,35)]:
            ttk.Label(row,text=label).pack(side='left'); e=ttk.Entry(row,textvariable=var,width=width); e.pack(side='left',padx=4,fill='x',expand=label=='Nội dung'); self.controls.append(e)
        self.manage_controls.append(self.btn(row,'Đổi tên tab',self.rename_tab,side='right'))
        ttk.Label(parent,text='Ctrl / Shift chọn nhiều tab. Font Times New Roman 15. Sắp xếp chỉ thay đổi vị trí tab.',style='Muted.TLabel').pack(anchor='w')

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
        self.notebook.select(2); self.editable=False
        def work():
            access=service.access(sid)
            if not access[2]: raise PermissionError(access[3])
            runner=SheetRunner(service,sid,self.stop,self.log,lambda n,total,msg:self.events.put(('progress',(n,total,msg))))
            result=runner.run(job,path,preview)
            return result,service.access(sid)
        def done(value):
            result,access=value; self.apply_access(sid,access); self.reclassify(True)
            from collections import Counter
            counts=Counter(r['status'] for r in result['results'].values())
            msg=('Xem trước — không ghi API' if preview else 'Kết quả')+f': {result["index"]}/{len(result["ids"])} tab | '+', '.join(f'{k}: {v}' for k,v in counts.items())
            self.add_log(msg); self.progress_text.set(msg); messagebox.showinfo('Kết quả',msg+'\nXem nhật ký để biết chi tiết.')
        self.launch(work,done,'Đang xử lý tab…',upload=True)

    def rename_tab(self):
        selected=self.remote_tree.selection()
        if len(selected)!=1: messagebox.showinfo('Đổi tên','Chọn đúng một tab.'); return
        p=next(x for x in self.remote.values() if str(x['sheetId'])==selected[0]); name=simpledialog.askstring('Đổi tên tab','Tên mới:',initialvalue=p['title'],parent=self)
        if not name or name==p['title']: return
        name=name.strip()
        if not name or len(name)>100 or any(c in name for c in '[]:*?/\\'): messagebox.showerror('Tên','Tên tab không hợp lệ.'); return
        sid=self.sid; service=self.service
        def work():
            _,tabs,edit,reason=service.access(sid)
            if not edit: raise PermissionError(reason)
            if any(x['title'].casefold()==name.casefold() and x['sheetId']!=p['sheetId'] for x in tabs.values()): raise ValueError('Tên đã tồn tại.')
            if not any(x['sheetId']==p['sheetId'] and x['title']==p['title'] for x in tabs.values()): raise ValueError('Tab đã thay đổi, kiểm tra lại.')
            service.write(service.sheets.spreadsheets().batchUpdate(spreadsheetId=sid,body={'requests':[{'updateSheetProperties':{'properties':{'sheetId':p['sheetId'],'title':name},'fields':'title'}}]}))
            return service.access(sid)
        def done(access): self.apply_access(sid,access); self.reclassify(True); self.add_log(p['title']+' → '+name)
        if messagebox.askyesno('Đổi tên',p['title']+' → '+name+'?'):
            self.editable=False; self.launch(work,done,'Đang đổi tên…')

    def ent(self,parent,var,r,c):
        e=ttk.Entry(parent,textvariable=var); e.grid(row=r,column=c,sticky='ew',padx=4,pady=3); self.controls.append(e); return e

    def btn(self,parent,text,cmd,grid=None,side=None,accent=False,locked=True):
        b=ttk.Button(parent,text=text,command=cmd,style='Accent.TButton' if accent else 'TButton')
        if grid: b.grid(row=grid[0],column=grid[1],padx=3,pady=2,sticky='ew')
        else: b.pack(side=side or 'left',padx=3,pady=2)
        if locked: self.controls.append(b)
        return b

    def table(self,parent,cols,mode):
        frame=ttk.Frame(parent); frame.pack(fill='both',expand=True)
        tree=ttk.Treeview(frame,columns=[x[0] for x in cols],show='headings',selectmode=mode,height=5)
        for name,label,width in cols: tree.heading(name,text=label); tree.column(name,width=width,minwidth=45,stretch=name not in ('n','gid','status'))
        y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview); x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview)
        tree.configure(yscrollcommand=y.set,xscrollcommand=x.set); y.pack(side='right',fill='y'); x.pack(side='bottom',fill='x'); tree.pack(fill='both',expand=True)
        return tree

    def save_config(self):
        CONFIG.write_text(json.dumps(dict(link=self.link.get(),folder=self.folder.get(),credentials=self.credentials.get(),recursive=self.recursive.get(),all_tabs=self.all_tabs.get()),ensure_ascii=False,indent=2),encoding='utf-8')

    def invalidate(self):
        self.editable=False; self.scan_state=None; self.access_status.set('Cấu hình thay đổi — hãy kiểm tra / đối chiếu lại.'); self.update_buttons()

    def upload_candidates(self, missing=False):
        policy='skip' if missing else POLICY_LABELS[self.policy.get()]
        return [e for i,e in enumerate(self.entries)
                if (e.status in ('Chưa có','Có một phần') if missing else i in self.selected)
                and e.status not in ('Lỗi file','Trùng nội bộ','Chưa đối chiếu')
                and (policy!='skip' or e.status!='Đã có')]

    def update_buttons(self):
        if hasattr(self,'upload_selected'):
            chosen=len(self.upload_candidates()); missing=len(self.upload_candidates(True))
            ready=bool(not self.busy and self.service and self.editable and self.scan_state==self.current_scan())
            self.upload_selected.configure(text=f'Đẩy file đã chọn ({len(self.selected)})',state='normal' if ready and chosen else 'disabled')
            self.upload_missing.configure(text=f'Đẩy tất cả chưa có ({missing})',state='normal' if ready and missing else 'disabled')
            if self.busy: hint='Đang xử lý — có thể bấm Dừng khi đang đẩy.'
            elif not self.service: hint='Đăng nhập Google trước.'
            elif not self.editable: hint='Cần quyền chỉnh sửa. Hãy kiểm tra quyền và quét / đối chiếu.'
            elif not ready: hint='Bấm Quét / đối chiếu để cập nhật danh sách trước khi đẩy.'
            elif not self.selected: hint=f'Chọn file bằng Ctrl / Shift / Ctrl+A. Có {missing} file thiếu tab.'
            elif not chosen: hint='File đã chọn không hợp lệ hoặc đã có tab và đang chọn chế độ bỏ qua.'
            else: hint=f'Có {chosen}/{len(self.selected)} file đã chọn đủ điều kiện đẩy. Lựa chọn được giữ khi đổi bộ lọc.'
            self.upload_hint.set(hint)
        for b in self.manage_controls: b.configure(state='normal' if not self.busy and self.editable and self.sid else 'disabled')

    def choose_credentials(self):
        p=filedialog.askopenfilename(filetypes=[('OAuth JSON','*.json')]);
        if p: self.credentials.set(p)
    def choose_folder(self):
        p=filedialog.askdirectory(initialdir=self.folder.get() or str(Path.home()));
        if p: self.folder.set(p)
    def open_sheet(self):
        try: webbrowser.open('https://docs.google.com/spreadsheets/d/'+spreadsheet_id(self.link.get())+'/edit')
        except Exception as e: messagebox.showerror('Link',str(e))
    def open_remote_tab(self,event):
        iid=self.remote_tree.identify_row(event.y)
        if iid and self.sid: webbrowser.open(f'https://docs.google.com/spreadsheets/d/{self.sid}/edit#gid={iid}')
    def open_data(self):
        if os.name=='nt': os.startfile(DATA)
        else: webbrowser.open(DATA.as_uri())
    def close(self):
        if self.busy:
            messagebox.showinfo('Đang chạy','Hãy bấm Dừng nếu đang đẩy, rồi chờ công việc hiện tại kết thúc.'); return
        self.save_config(); self.destroy()
    def log(self,msg): self.events.put(('log',msg))
    def add_log(self,msg):
        line=f'[{datetime.now():%H:%M:%S}] {msg}\n'
        self.log_widget.configure(state='normal'); self.log_widget.insert('end',line); self.log_widget.see('end'); self.log_widget.configure(state='disabled')
        try:
            with LOG.open('a',encoding='utf-8') as f: f.write(f'{datetime.now():%Y-%m-%d} {line}')
        except OSError: pass
    def launch(self,work,done,label,upload=False):
        if self.busy: return
        self.save_config(); self.busy=True; self.stop.clear(); self.progress_text.set(label); self.progress.configure(value=0)
        for c in self.controls: c.state(['disabled'])
        self.stop_btn.configure(state='normal' if upload else 'disabled'); self.update_buttons()
        def run():
            try: self.events.put(('done',(done,work(),None)))
            except Exception as e: self.events.put(('done',(done,None,e)))
        threading.Thread(target=run,daemon=True).start()
    def poll(self):
        try:
            while True:
                kind,value=self.events.get_nowait()
                if kind=='log': self.add_log(value)
                elif kind=='progress':
                    n,total,msg=value; self.progress.configure(maximum=max(1,total),value=n); self.progress_text.set(msg)
                elif kind=='done':
                    callback,result,err=value; self.busy=False
                    for c in self.controls: c.state(['!disabled'])
                    self.stop_btn.configure(state='disabled'); self.progress_text.set('Sẵn sàng')
                    if err:
                        if self.service is None: self.auth_status.set('Chưa đăng nhập / xác thực lỗi')
                        if not self.editable: self.access_status.set('Chưa xác minh quyền — xem nhật ký')
                        self.add_log('LỖI: '+str(err)); messagebox.showerror('Lỗi',str(err))
                    else:
                        try: callback(result)
                        except Exception as e: self.add_log('LỖI: '+str(e)); messagebox.showerror('Lỗi',str(e))
                    self.update_buttons()
        except queue.Empty: pass
        self.after(80,self.poll)
    def connect(self,force):
        path=Path(self.credentials.get());
        if not path.is_file(): messagebox.showerror('OAuth','Chọn file OAuth Desktop JSON trước.'); return
        self.service=None; self.remote={}; self.sid=None; self.editable=False; self.scan_state=None; self.auth_status.set('Đang xác thực…'); self.access_status.set('Chưa kiểm tra quyền'); self.render_remote(); self.reclassify(False)
        def work():
            service=login(path,TOKEN,force); return service,service.account()
        def done(result):
            self.service,user=result; self.account=user.get('emailAddress') or user.get('displayName') or 'Google'; self.auth_status.set('Đã đăng nhập: '+self.account); self.add_log('Đăng nhập thành công: '+self.account)
        self.launch(work,done,'Đang xác thực Google (trình duyệt)…')
    def logout(self):
        if TOKEN.exists(): TOKEN.unlink()
        self.service=None; self.account=''; self.auth_status.set('Chưa đăng nhập'); self.remote={}; self.sid=None; self.editable=False; self.scan_state=None; self.access_status.set('Chưa kiểm tra quyền'); self.render_remote(); self.reclassify(False); self.update_buttons(); self.add_log('Đã xóa phiên đăng nhập cục bộ.')
    def apply_access(self,sid,access):
        name,self.remote,self.editable,reason=access; self.sid=sid; self.access_status.set(f'{name} | {reason} | {len(self.remote)} tab'); self.add_log(f'{name} | {reason} | {len(self.remote)} tab'); self.render_remote()
    def check_access(self):
        if not self.service: messagebox.showinfo('Google','Đăng nhập Google trước.'); return
        try: sid=spreadsheet_id(self.link.get())
        except Exception as e: messagebox.showerror('Link',str(e)); return
        self.editable=False; self.scan_state=None; self.remote={}; self.sid=None; self.render_remote(); self.reclassify(False)
        self.access_status.set('Đang kiểm tra…')
        def done(access): self.apply_access(sid,access); self.reclassify(True)
        self.launch(lambda:self.service.access(sid),done,'Đang kiểm tra quyền truy cập…')
    def current_scan(self): return (self.link.get(),self.folder.get(),self.recursive.get(),self.all_tabs.get(),self.credentials.get())
    def refresh(self):
        state=self.current_scan(); link,folder,recursive,all_tabs,_=state
        if not folder or not Path(folder).is_dir(): messagebox.showerror('Thư mục','Chọn thư mục Excel hợp lệ.'); return
        service=self.service; self.editable=False; self.scan_state=None; self.remote={}; self.sid=None; self.render_remote(); self.reclassify(False)
        def work():
            entries=scan(Path(folder),recursive,all_tabs); access=None; sid=None; err=None
            if service:
                try: sid=spreadsheet_id(link); access=service.access(sid)
                except Exception as e: err=str(e)
            return entries,sid,access,err
        def done(result):
            self.entries,sid,access,err=result; self.selected.clear()
            if access: self.apply_access(sid,access); self.scan_state=state
            else: self.access_status.set('Chưa đối chiếu Google: '+(err or 'chưa đăng nhập')); self.add_log(self.access_status.get())
            self.reclassify(bool(access)); self.add_log(f'Quét {len(self.entries)} file Excel.'); self.notebook.select(0)
        self.launch(work,done,'Đang quét Excel và đối chiếu…')
    def reclassify(self,online): classify(self.entries,self.remote,online); self.render_files()
    def render_files(self):
        if not hasattr(self,'tree'): return
        self.rendering=True; self.tree.delete(*self.tree.get_children()); query=self.query.get().casefold().strip(); filt=self.filter.get()
        for i,e in enumerate(self.entries):
            targets=', '.join(t for _,t in e.targets)
            if (filt!='Tất cả' and filt!=e.status) or (query and query not in f'{e.path} {targets} {e.detail}'.casefold()): continue
            self.tree.insert('','end',iid=str(i),values=(i+1,e.path.name,targets,e.status,e.detail),tags=(e.status,))
        visible=set(self.tree.get_children()); self.tree.selection_set([str(i) for i in self.selected if str(i) in visible]); self.rendering=False; self.update_summary()
    def selection_changed(self,event=None):
        if getattr(self,'rendering',False): return
        visible={int(i) for i in self.tree.get_children()}; self.selected.difference_update(visible); self.selected.update(int(i) for i in self.tree.selection()); self.update_summary()
    def select_all(self): self.tree.selection_set(self.tree.get_children()); self.selection_changed()
    def clear_selection(self): self.selected.clear(); self.tree.selection_remove(self.tree.selection()); self.update_summary()
    def update_summary(self):
        from collections import Counter
        c=Counter(e.status for e in self.entries); self.summary.set(f'{len(self.entries)} file  |  Chưa có: {c["Chưa có"]}  |  Đã có: {c["Đã có"]}  |  Một phần: {c["Có một phần"]}  |  Lỗi/trùng: {c["Lỗi file"]+c["Trùng nội bộ"]}  |  Đã chọn: {len(self.selected)}')
        self.update_buttons()
    def render_remote(self):
        self.remote_tree.delete(*self.remote_tree.get_children())
        for n,p in enumerate(sorted(self.remote.values(),key=lambda p:p.get('index',0)),1):
            g=p.get('gridProperties',{}); self.remote_tree.insert('','end',iid=str(p['sheetId']),values=(n,p['title'],p['sheetId'],'Ẩn' if p.get('hidden') else 'Có',f'{g.get("rowCount","?")} × {g.get("columnCount","?")}'))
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
        if not self.service or not self.editable or self.scan_state!=self.current_scan(): messagebox.showerror('Đẩy','Hãy quét và kiểm tra quyền lại.'); return
        chosen=self.upload_candidates(missing)
        policy='skip' if missing else POLICY_LABELS[self.policy.get()]
        if not chosen: messagebox.showinfo('Đẩy','Không có file hợp lệ cần đẩy.'); return
        note='Bỏ qua tab đã có.' if policy=='skip' else 'Tạo tên mới khi trùng.' if policy=='rename' else 'Đổi tên tab cũ thành bản lưu, tạo tab mới đúng tên. GID thay đổi; công thức tham chiếu có thể vẫn trỏ vào tab cũ.'
        if not messagebox.askyesno('Xác nhận đẩy',f'Tài khoản: {self.account}\nTrang tính: {self.sid}\n{len(chosen)} file / {sum(len(e.targets) for e in chosen)} tab dự kiến\n{note}\n\nTiếp tục?'): return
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
            if access: self.apply_access(sid,access); self.reclassify(True)
            else: self.remote={}; self.render_remote(); self.reclassify(False); self.scan_state=None; self.access_status.set('Cần kiểm tra lại: '+str(err))
            msg=f'Đã xử lý {processed}/{total} file | Đẩy {ok} tab | Bỏ qua {skip} tab | {errors} file có lỗi/cảnh báo'
            self.add_log(msg); self.progress_text.set(msg); messagebox.showinfo('Kết quả',msg+'\nXem nhật ký để kiểm tra chi tiết.')
        self.launch(work,done,'Bắt đầu đẩy…',upload=True)

if __name__=='__main__': App().mainloop()
