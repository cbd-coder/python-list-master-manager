# MasterList Manager v0.8：Excelを取り込み、マスターと用途別リストを一元管理する。
# 標準ライブラリとopenpyxlを利用する。
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import sqlite3, json, uuid, hashlib, re, os, sys, subprocess
from pathlib import Path
from datetime import date, datetime
from openpyxl import load_workbook, Workbook

# ローカルDBと共有ワークスペースを分離し、共有DBは直接編集しない。
import shutil, socket, tempfile
HOME_ROOT = Path.home() / 'MasterListData'
HOME_ROOT.mkdir(exist_ok=True)
ROOT = HOME_ROOT
OPERATOR = os.environ.get('USERNAME') or os.environ.get('USER') or 'Local user'
SESSION = None
READ_ONLY = False
SCHEMA = ('CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);'
          'CREATE TABLE IF NOT EXISTS records (id TEXT PRIMARY KEY, data TEXT, active INTEGER);'
          'CREATE TABLE IF NOT EXISTS views (name TEXT PRIMARY KEY, config TEXT);'
          'CREATE TABLE IF NOT EXISTS exports (id INTEGER PRIMARY KEY, name TEXT, path TEXT, stamp TEXT, count INTEGER, digest TEXT, snapshot TEXT);'
          'CREATE TABLE IF NOT EXISTS audit (id INTEGER PRIMARY KEY, stamp TEXT, action TEXT, record_id TEXT, before_data TEXT, after_data TEXT);')

def init_db(conn):
    conn.executescript(SCHEMA)
    if 'operator' not in {r[1] for r in conn.execute('PRAGMA table_info(audit)')}:
        conn.execute("ALTER TABLE audit ADD COLUMN operator TEXT DEFAULT ''")
    conn.commit()

# ファイルの内容を比較し、編集中の外部変更を検出する。
def file_hash(path):
    with Path(path).open('rb') as f:
        return hashlib.file_digest(f, 'sha256').hexdigest()

# 共有先と同じディレクトリに一時ファイルを書き、完全なファイルだけを公開する。
def atomic_copy(source, target):
    target=Path(target)
    fd,tmp=tempfile.mkstemp(prefix='.masterlist-',suffix='.tmp',dir=target.parent)
    try:
        with os.fdopen(fd,'wb') as out, Path(source).open('rb') as inp:
            shutil.copyfileobj(inp,out); out.flush(); os.fsync(out.fileno())
        os.replace(tmp,target)
    finally:
        Path(tmp).unlink(missing_ok=True)

# DBの整合性と基本テーブルを確認する（読み取りのみ）。
def check_db(path):
    c=sqlite3.connect(Path(path).resolve().as_uri()+'?mode=ro',uri=True)
    try:
        if c.execute('PRAGMA integrity_check').fetchone()[0]!='ok': raise ValueError('Database integrity check failed.')
        if not {'settings','records','views','exports','audit'}.issubset({r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}): raise ValueError('Not a MasterList database.')
    finally: c.close()

# 排他ロックを取得し、共有スナップショットをローカルへ取り込む。
class Workspace:
    def __init__(self, folder, operator):
        self.folder=Path(folder).resolve(); self.operator=operator
        self.target=self.folder/'masterlist.sqlite3'; self.lock=self.folder/'.masterlist-edit.lock'
        self.token=uuid.uuid4().hex; self.root=HOME_ROOT/'Workspaces'/self.token
        self.local=self.root/'masterlist.sqlite3'; self.base=None

    def acquire(self, create=False, seed=False):
        self.folder.mkdir(parents=True,exist_ok=True)
        if create and self.target.exists(): raise FileExistsError('Workspace already exists. Use Open shared workspace.')
        if not create and not self.target.is_file(): raise FileNotFoundError('No shared database found.')
        try: self.lock.mkdir()
        except FileExistsError:
            owner='Unknown (lock may be incomplete)'
            try: owner=(self.lock/'owner.json').read_text(encoding='utf-8')
            except OSError: pass
            raise RuntimeError('Workspace is locked.\n'+owner)
        try:
            (self.lock/'owner.json').write_text(json.dumps({'token':self.token,'operator':self.operator,'computer':socket.gethostname(),'started':datetime.now().isoformat()},ensure_ascii=False),encoding='utf-8')
            self.root.mkdir(parents=True)
            (self.root/'session.json').write_text(json.dumps({'folder':str(self.folder),'token':self.token,'operator':self.operator},ensure_ascii=False),encoding='utf-8')
            if create:
                if self.target.exists(): raise FileExistsError('Workspace already exists.')
                c=sqlite3.connect(self.local)
                try:
                    if seed and (HOME_ROOT/'masterlist.sqlite3').exists():
                        src=sqlite3.connect(HOME_ROOT/'masterlist.sqlite3')
                        try: src.backup(c)
                        finally: src.close()
                    init_db(c)
                finally: c.close()
                check_db(self.local); atomic_copy(self.local,self.target)
            else:
                check_db(self.target); atomic_copy(self.target,self.local)
            self.base=file_hash(self.target)
            (self.root/'base.txt').write_text(self.base,encoding='ascii')
        except Exception:
            self.release(); raise

    def owns_lock(self):
        try: return json.loads((self.lock/'owner.json').read_text(encoding='utf-8'))['token']==self.token
        except (OSError,ValueError,KeyError): return False

    def release(self):
        if not self.owns_lock(): return
        (self.lock/'owner.json').unlink(); self.lock.rmdir()

    # 公開直前に所有権・旧版の一致を確認し、共有先の旧版を退避する。
    def publish(self, conn):
        if not self.owns_lock(): raise RuntimeError('Editing lock lost. Local work retained.')
        if file_hash(self.target)!=self.base: raise RuntimeError('Shared database changed externally. Local work retained; do not overwrite.')
        snapshot=self.root/('publish-'+uuid.uuid4().hex+'.sqlite3')
        conn.commit(); dest=sqlite3.connect(snapshot)
        try: conn.backup(dest)
        finally: dest.close()
        check_db(snapshot)
        backups=self.folder/'Backups'; backups.mkdir(exist_ok=True)
        atomic_copy(self.target,backups/('shared_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'_'+self.token[:8]+'.sqlite3'))
        if not self.owns_lock() or file_hash(self.target)!=self.base: raise RuntimeError('Shared workspace changed. Publish cancelled.')
        atomic_copy(snapshot,self.target); self.base=file_hash(self.target)
        (self.root/'base.txt').write_text(self.base,encoding='ascii')
        self.release()

# 起動時に個人・共有・閲覧専用モードを選ぶ。
def choose_workspace():
    global ROOT, OPERATOR, SESSION, READ_ONLY
    w=tk.Tk(); w.title('MasterList | Choose workspace'); w.geometry('650x390')
    panel=ttk.Frame(w,padding=20); panel.pack(fill='both',expand=True)
    ttk.Label(panel,text='Choose workspace',font=('Segoe UI',20,'bold')).pack(anchor='w')
    mode=tk.StringVar(value='local'); folder=tk.StringVar(); operator=tk.StringVar(value=OPERATOR); seed=tk.BooleanVar(value=False)
    for val,label in [('local','Local workspace (existing data)'),('create','Create shared workspace'),('open','Open shared workspace — edit'),('read','Open shared workspace — read only')]:
        ttk.Radiobutton(panel,text=label,value=val,variable=mode).pack(anchor='w',pady=2)
    ttk.Label(panel,text='Shared folder (approved SMB network share; not cloud sync)').pack(anchor='w',pady=(10,0))
    bar=ttk.Frame(panel); bar.pack(fill='x'); ttk.Entry(bar,textvariable=folder).pack(side='left',fill='x',expand=True)
    def browse():
        x=filedialog.askdirectory(parent=w)
        if x: folder.set(x)
    ttk.Button(bar,text='Browse',command=browse).pack(side='left')
    ttk.Label(panel,text='Operator name (self-reported)').pack(anchor='w'); ttk.Entry(panel,textvariable=operator).pack(fill='x')
    ttk.Checkbutton(panel,text='Copy existing local data when creating a shared workspace',variable=seed).pack(anchor='w')
    result=[False]
    def start():
        global ROOT, OPERATOR, SESSION, READ_ONLY
        try:
            OPERATOR=operator.get().strip()
            if not OPERATOR: raise ValueError('Enter operator name.')
            if mode.get()!='local':
                if not folder.get().strip(): raise ValueError('Select a shared folder.')
                ws=Workspace(folder.get(),OPERATOR)
                if any(x in str(ws.folder).casefold() for x in ('onedrive','sharepoint','dropbox','google drive')): raise ValueError('Cloud-synchronised folders are not supported.')
                if ws.folder==HOME_ROOT.resolve() or HOME_ROOT.resolve() in ws.folder.parents: raise ValueError('Choose a folder outside MasterListData.')
                if mode.get()=='read':
                    ws.root.mkdir(parents=True); atomic_copy(ws.target,ws.local); check_db(ws.local); ROOT=ws.root; READ_ONLY=True
                else:
                    ws.acquire(create=mode.get()=='create',seed=seed.get()); ROOT=ws.root; SESSION=ws
            result[0]=True; w.destroy()
        except Exception as e: messagebox.showerror('Workspace',str(e),parent=w)
    ttk.Button(panel,text='Open',command=start).pack(anchor='e',pady=10)
    w.mainloop(); return result[0]

# 起動後に選択されたローカルDBを開く。閲覧モードでも旧形式の移行はコピー上で実施する。
def open_database():
    c=sqlite3.connect(ROOT/'masterlist.sqlite3'); init_db(c)
    if READ_ONLY: c.execute('PRAGMA query_only=ON')
    return c

# 操作内容と変更前後のデータを監査履歴に記録する。
def audit(action, i='', before=None, after=None):
    db.execute('INSERT INTO audit(stamp,action,record_id,before_data,after_data,operator) VALUES (?,?,?,?,?,?)', (datetime.now().isoformat(timespec='seconds'),action,i,json.dumps(before,ensure_ascii=False),json.dumps(after,ensure_ascii=False),OPERATOR))

# SQLiteのバックアップAPIで現在のDBを日時付きファイルに保存する。
def backup_database():
    folder=ROOT/'Backups'; folder.mkdir(exist_ok=True)
    path=folder/('masterlist_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'.sqlite3')
    dest=sqlite3.connect(path)
    try: db.backup(dest)
    finally: dest.close()
    return path

# 列名と出力データからハッシュ値を作り、前回出力との一致を判定する。
def digest(h,r):
    return hashlib.sha256(json.dumps([h,r],ensure_ascii=False).encode()).hexdigest()

# 保存設定に従って絞り込み・並び替え・採番を行い、出力用の一覧を生成する。
def output_config(c):
    # 各抽出条件を比較し、ANDまたはORで対象を判定する。
    def matches(d):
        filters=c.get('filters', [{'field':c.get('field',''),'value':c.get('value','')}])
        checks=[d.get(x['field'],'').casefold()==x['value'].casefold() for x in filters if x['field']]
        return not checks or (any(checks) if c.get('logic')=='OR' else all(checks))
    # 有効状態と抽出条件を適用してから、指定順に並び替える。
    selected=[(i,d) for i,d,a in records(c['active']) if matches(d)]
    for spec in reversed(c.get('sort',[])):
        field=spec.get('field','')
        if not field: continue
        # 数値項目は数値として、それ以外は文字列として並び替える。
        def key(row):
            v=row[1].get(field,'').strip()
            if field_rules().get(field,{}).get('type')=='Number':
                try:
                    from decimal import Decimal
                    n=Decimal(v)
                    if n.is_finite(): return (0,n)
                except Exception: pass
            return (1,v.casefold())
        nonblank=[r for r in selected if r[1].get(field,'').strip()]
        blank=[r for r in selected if not r[1].get(field,'').strip()]
        selected=sorted(nonblank,key=key,reverse=spec.get('descending',False))+blank
    headers=list(c['columns'])
    rows=[(i,[d.get(h,'') for h in headers]) for i,d in selected]
    num=c.get('numbering',{})
    # 通し番号はマスターに保存せず、抽出・整列後の行に付与する。
    if num.get('enabled'):
        heading=num.get('heading','No.')
        headers.insert(0,heading)
        rows=[(i,[str(num.get('start',1)+j).zfill(num.get('width',1))]+vals) for j,(i,vals) in enumerate(rows)]
    return headers,rows

# ファイル名に使用できない文字を置換する。
def safe_name(n):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', n).strip(' .') or 'List'

# Excelを生成し、既存ファイルを上書きせず保存して出力履歴を登録する。
def write_export(name,h,r,p):
    p=Path(p)
    wb=Workbook(); ws=wb.active; ws.title='List'; ws.append(h)
    for _,vals in r: ws.append(vals)
    for row in ws:
        for cell in row: cell.data_type='s'
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    from openpyxl.styles import Font, PatternFill
    for cell in ws[1]:
        cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='183347')
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width=min(55,max(12,max(len(str(c.value or '')) for c in col)+3))
    # Exclusive creation prevents accidental overwrite even after preview.
    created=False
    try:
        with p.open('xb') as stream:
            created=True; wb.save(stream)
    except Exception:
        if created: p.unlink(missing_ok=True)
        raise
    finally: wb.close()
    with db:
        db.execute('INSERT INTO exports(name,path,stamp,count,digest,snapshot) VALUES (?,?,?,?,?,?)',(name,str(p),datetime.now().isoformat(timespec='seconds'),len(r),digest(h,r),json.dumps([h,r],ensure_ascii=False)))

# DBから各管理項目の入力ルールを取得する。
def field_rules():
    row=db.execute("SELECT value FROM settings WHERE key='field_rules'").fetchone()
    return json.loads(row[0]) if row else {}

# 午前0時付きの日時を日付だけの文字列に整える。
def clean_date(v):
    return v[:10] if re.fullmatch(r'\d{4}-\d{2}-\d{2}T00:00:00',v) else v

# DBに保存された管理項目名を取得する。
def fields():
    r = db.execute("SELECT value FROM settings WHERE key='fields'").fetchone()
    return json.loads(r[0]) if r else []

# マスターレコードを取得し、必要に応じて有効なものだけに絞る。
def records(active_only=False):
    return [(i,{k:clean_date(v) for k,v in json.loads(d).items()},a) for i,d,a in db.execute('SELECT id,data,active FROM records' + (' WHERE active=1' if active_only else '') + ' ORDER BY rowid')]

# Excelのセル値を保存用の文字列に変換する。
def value(v):
    if isinstance(v,datetime): return v.date().isoformat() if v.time()==datetime.min.time() else v.isoformat()
    if isinstance(v,date): return v.isoformat()
    return '' if v is None else str(v)

# 画面表示とユーザー操作を管理するTkinterアプリケーション。
class App(tk.Tk):
    # メイン画面、各タブ、操作ボタンとイベント処理を初期化する。
    def __init__(self):
        super().__init__(); self.title('MasterList Manager | v0.8'); self.geometry('1250x760'); self.minsize(980,600)
        # 配色と余白を統一し、左側にナビゲーションを配置する。
        style=ttk.Style(self); style.theme_use('clam')
        style.configure('.',font=('Segoe UI',10),background='#f5f8fa',foreground='#183347')
        style.configure('TButton',padding=(12,8),background='#ffffff',bordercolor='#d1dce3',relief='flat')
        style.map('TButton',background=[('active','#dcece9'),('pressed','#c5e2dc')])
        style.configure('Treeview',rowheight=32,background='#ffffff',fieldbackground='#ffffff',borderwidth=0)
        style.configure('Treeview.Heading',background='#183347',foreground='white',font=('Segoe UI',10,'bold'),padding=7)
        style.map('Treeview',background=[('selected','#c5e2dc')],foreground=[('selected','#183347')])
        style.configure('TFrame',background='#f5f8fa'); style.configure('TLabel',background='#f5f8fa',foreground='#183347')
        style.configure('TCheckbutton',background='#f5f8fa'); style.configure('TNotebook',background='#f5f8fa',borderwidth=0)
        # Notebookのタブを隠し、従来の画面切替処理をそのまま利用する。
        style.layout('TNotebook.Tab',[])
        self.configure(background='#f5f8fa')
        shell=tk.Frame(self,bg='#f5f8fa'); shell.pack(fill='both',expand=True)
        self.sidebar=tk.Frame(shell,bg='#183347',width=190); self.sidebar.pack(side='left',fill='y'); self.sidebar.pack_propagate(False)
        tk.Label(self.sidebar,text='MasterList',bg='#183347',fg='white',font=('Segoe UI',19,'bold')).pack(anchor='w',padx=16,pady=(24,0))
        tk.Label(self.sidebar,text='DATA MANAGEMENT',bg='#183347',fg='#90b7c4',font=('Segoe UI',9)).pack(anchor='w',padx=16,pady=(0,26))
        self.nav_buttons=[]
        main=ttk.Frame(shell,padding=12); main.pack(side='left',fill='both',expand=True)
        self.page_title=ttk.Label(main,text='Dashboard',font=('Segoe UI',23,'bold')); self.page_title.pack(anchor='w',padx=8,pady=(5,12))
        self.tabs=ttk.Notebook(main); self.tabs.pack(fill='both',expand=True)
        self.master_tab=ttk.Frame(self.tabs,padding=12); self.views=ttk.Frame(self.tabs,padding=12)
        self.dashboard=ttk.Frame(self.tabs,padding=18); self.tabs.add(self.dashboard,text='Dashboard'); self.tabs.add(self.master_tab,text='Master Data'); self.tabs.add(self.views,text='List Designer'); self.history_tab=ttk.Frame(self.tabs,padding=12); self.tabs.add(self.history_tab,text='Export History'); self.settings_tab=ttk.Frame(self.tabs,padding=12); self.tabs.add(self.settings_tab,text='Field Settings')
        bar=ttk.Frame(self.master_tab); bar.pack(fill='x',pady=5)
        for label,fn in [('Import Excel',self.import_excel),('Add Record',lambda:self.edit()),('Edit Selected',self.edit_selected),('Toggle Active',self.toggle)]: ttk.Button(bar,text=label,command=fn).pack(side='left',padx=3)
        self.master_filter=tk.StringVar(value='All'); self.search=tk.StringVar(); ttk.Entry(bar,textvariable=self.search).pack(side='right'); ttk.Label(bar,text='Search:').pack(side='right'); self.search.trace_add('write',lambda *_:self.refresh_master())
        extra=ttk.Frame(self.master_tab); extra.pack(fill='x',pady=4)
        ttk.Button(extra,text='Delete Selected Records',command=self.delete_records).pack(side='left',padx=3)
        ttk.Label(extra,text='Show:').pack(side='left',padx=8)
        mf=ttk.Combobox(extra,textvariable=self.master_filter,values=['All','Active','Inactive'],state='readonly',width=12); mf.pack(side='left'); mf.bind('<<ComboboxSelected>>',lambda e:self.refresh_master())
        self.mt=self.tree(self.master_tab); self.mt.bind('<Double-1>',lambda e:self.edit_selected())
        self.status=ttk.Label(self.master_tab); self.status.pack(anchor='w',pady=5)
        top=ttk.Frame(self.views); top.pack(fill='x')
        ttk.Label(top,text='Saved list:').pack(side='left'); self.saved=ttk.Combobox(top,state='readonly',width=24); self.saved.pack(side='left',padx=5); self.saved.bind('<<ComboboxSelected>>',self.load_view)
        ttk.Label(top,text='List name:').pack(side='left'); self.name=tk.StringVar(value='New List'); ttk.Entry(top,textvariable=self.name).pack(side='left',padx=5)
        ttk.Button(top,text='Save List',command=self.save_view).pack(side='left'); ttk.Button(top,text='Export Excel',command=self.export).pack(side='left',padx=5)
        tools=ttk.Frame(self.views); tools.pack(fill='x',pady=5); ttk.Button(tools,text='Export All Saved Lists',command=self.export_all).pack(side='left'); ttk.Label(tools,text='Save List saves settings only. Exports never overwrite.').pack(side='left',padx=12)
        body=ttk.Panedwindow(self.views,orient='horizontal'); body.pack(fill='both',expand=True,pady=10)
        left=ttk.Frame(body,padding=8); right=ttk.Frame(body,padding=8); body.add(left,weight=1); body.add(right,weight=4)
        ttk.Label(left,text='Include fields').pack(anchor='w')
        fieldbox=ttk.Frame(left); fieldbox.pack(fill='both',expand=True)
        canvas=tk.Canvas(fieldbox,highlightthickness=0,height=115,background='#f5f8fa'); scroll=ttk.Scrollbar(fieldbox,command=canvas.yview); scroll.pack(side='right',fill='y'); canvas.pack(fill='both',expand=True); canvas.configure(yscrollcommand=scroll.set)
        self.checkframe=ttk.Frame(canvas); win=canvas.create_window((0,0),window=self.checkframe,anchor='nw'); self.checkframe.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all'))); canvas.bind('<Configure>',lambda e:canvas.itemconfigure(win,width=e.width))
        self.checkvars={}; self.order=[]
        ttk.Label(left,text='Column order').pack(anchor='w'); orderbar=ttk.Frame(left); orderbar.pack(fill='x'); self.orderbox=tk.Listbox(orderbar,height=4,exportselection=False); self.orderbox.pack(side='left',fill='both',expand=True)
        arrows=ttk.Frame(orderbar); arrows.pack(side='right'); ttk.Button(arrows,text='Up',command=lambda:self.move_column(-1)).pack(); ttk.Button(arrows,text='Down',command=lambda:self.move_column(1)).pack()
        self.active=tk.BooleanVar(value=True); ttk.Checkbutton(left,text='Active records only',variable=self.active,command=self.refresh_view).pack(anchor='w')
        self.numbering={}; self.sort_specs=[]; self.filters=[]; self.logic=tk.StringVar(value='AND'); self.filter_summary=ttk.Label(left,text='No filters',wraplength=220); self.filter_summary.pack(anchor='w'); ttk.Button(left,text='Edit filters...',command=self.edit_filters).pack(fill='x')
        ttk.Button(left,text='Numbering & Sorting...',command=self.edit_numbering).pack(fill='x',pady=(5,0)); self.vt=self.tree(right); self.vstatus=ttk.Label(right); self.vstatus.pack(anchor='w'); self.reset_fields(); self.refresh_saved(); self.refresh_master(); self.refresh_view()
        hb=ttk.Frame(self.history_tab); hb.pack(fill='x',pady=5)
        for label,action in [('Refresh',self.refresh_history),('Open File',lambda:self.open_history('file')),('Open Folder',lambda:self.open_history('folder')),('Copy Path',lambda:self.open_history('copy'))]: ttk.Button(hb,text=label,command=action).pack(side='left',padx=3)
        self.ht=self.tree(self.history_tab); self.ht.bind('<Double-1>',lambda e:self.open_history('file')); self.refresh_history()
        sb=ttk.Frame(self.settings_tab); sb.pack(fill='x',pady=5)
        for label,action in [('Add Field',lambda:self.field_dialog()),('Edit Field',self.edit_field),('Delete Field',self.delete_field)]: ttk.Button(sb,text=label,command=action).pack(side='left',padx=3)
        ttk.Label(self.settings_tab,text='Configure input fields. Changes affect all records and saved lists.').pack(anchor='w')
        self.ft=self.tree(self.settings_tab); self.refresh_fields(); self.tabs.bind('<<NotebookTabChanged>>',lambda e:(self.refresh_history(),self.refresh_dashboard())); self.build_dashboard(); self.refresh_dashboard(); self.build_protection(); self.build_navigation(); self.protocol('WM_DELETE_WINDOW',self.close_workspace)
    # 各画面への移動ボタンを作成し、選択中の画面を強調表示する。
    def build_navigation(self):
        for tab in self.tabs.tabs():
            label=self.tabs.tab(tab,'text')
            b=tk.Button(self.sidebar,text=label,anchor='w',padx=16,pady=10,bd=0,relief='flat',bg='#183347',fg='white',activebackground='#30586a',activeforeground='white',font=('Segoe UI',11),command=lambda t=tab:self.tabs.select(t))
            b.pack(fill='x',padx=8,pady=2); self.nav_buttons.append((tab,b))
        tk.Label(self.sidebar,text='v0.8 | '+('Read only' if READ_ONLY else 'Shared editing' if SESSION else 'Local workspace'),bg='#183347',fg='#90b7c4',font=('Segoe UI',9)).pack(side='bottom',pady=16)
        if SESSION:
            tk.Button(self.sidebar,text='Save & Release',command=self.close_workspace,bg='#287d70',fg='white',padx=8,pady=8).pack(fill='x',padx=8,pady=8)
        if SESSION:
            tk.Label(self.sidebar,text=str(SESSION.folder),bg='#183347',fg='#90b7c4',wraplength=165,font=('Segoe UI',9)).pack(pady=4)
        if SESSION or READ_ONLY:
            tk.Label(self.sidebar,text=OPERATOR,bg='#183347',fg='white',wraplength=165).pack(pady=4)
        self.tabs.bind('<<NotebookTabChanged>>',self.refresh_navigation,add='+'); self.refresh_navigation()
    # 共有編集を終了する際は明示的に公開するか破棄するかを確認する。
    def close_workspace(self):
        if not SESSION: self.destroy(); return
        choice=messagebox.askyesnocancel('Shared workspace','Publish ALL saved changes to the shared master and release editing rights?\nYes: publish / No: discard local changes / Cancel: keep editing',parent=self)
        if choice is None: return
        try:
            if choice: SESSION.publish(db)
            else:
                if not messagebox.askyesno('Discard changes','Release without publishing? Local recovery copy is retained; exported Excel files remain.',parent=self): return
                SESSION.release()
            self.destroy()
        except Exception as e: messagebox.showerror('Workspace update failed',str(e)+'\nLocal recovery copy: '+str(ROOT),parent=self)
    # 閲覧専用モードで更新操作を禁止する。
    def can_edit(self):
        if not READ_ONLY: return True
        messagebox.showinfo('Read only','Open the shared workspace in edit mode to change data or export.',parent=self); return False

    # ダッシュボードからの画面移動にも対応する。
    def refresh_navigation(self,event=None):
        current=self.tabs.select()
        for tab,b in self.nav_buttons:
            b.configure(bg='#30586a' if tab==current else '#183347')
        if current:self.page_title.configure(text=self.tabs.tab(current,'text'))
    # 縦横スクロール付きの一覧テーブルを作成する。
    def tree(self,parent):
        frame=ttk.Frame(parent); frame.pack(fill='both',expand=True); tree=ttk.Treeview(frame,show='headings'); y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview); x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview); tree.configure(yscrollcommand=y.set,xscrollcommand=x.set); y.pack(side='right',fill='y'); x.pack(side='bottom',fill='x'); tree.pack(fill='both',expand=True); return tree
    # 一覧の列・行を再描画し、列幅と交互の背景色を設定する。
    def fill(self,tree,headers,rows):
        tree.delete(*tree.get_children()); keys=[str(i) for i in range(len(headers))]; tree['columns']=keys
        for idx,(k,h) in enumerate(zip(keys,headers)): tree.heading(k,text=h); tree.column(k,width=min(360,max(95,12+7*max([len(h)]+[len(str(v[idx])) for _,v in rows[:200] if idx<len(v)]))),minwidth=65)
        tree.tag_configure('odd',background='#edf4f6')
        for j,(i,vals) in enumerate(rows): tree.insert('', 'end',iid=i,values=vals,tags=('odd',) if j%2 else ())
    # 件数サマリー、操作ボタン、保存済みリストの画面を構築する。
    def build_dashboard(self):
        ttk.Label(self.dashboard,text='Overview of your master data').pack(anchor='w')
        top=ttk.Frame(self.dashboard); top.pack(fill='x',pady=15); self.metrics=[]
        for label in ['Total records','Active records','Saved lists','Pending / not exported']:
            card=ttk.Frame(top,padding=14,relief='solid'); card.pack(side='left',fill='x',expand=True,padx=4); ttk.Label(card,text=label).pack(anchor='w'); val=ttk.Label(card,font=('Segoe UI',22,'bold')); val.pack(anchor='w'); self.metrics.append(val)
        bar=ttk.Frame(self.dashboard); bar.pack(fill='x',pady=8)
        for label,fn in [('Master Data',lambda:self.tabs.select(self.master_tab)),('Create List',self.new_view),('Export All',self.export_all)]:ttk.Button(bar,text=label,command=fn).pack(side='left',padx=4)
        ttk.Label(self.dashboard,text='Saved lists — double-click to open',font=('Segoe UI',12,'bold')).pack(anchor='w'); self.dt=self.tree(self.dashboard); self.dt.bind('<Double-1>',self.open_dashboard_list)
    # 件数と前回出力との差分状態を集計して表示する。
    def refresh_dashboard(self):
        if not hasattr(self,'dt'):return
        rr=records(); items=[]; pending=0
        for n,c in db.execute('SELECT name,config FROM views ORDER BY name'):
            h,r=output_config(json.loads(c)); last=db.execute('SELECT digest FROM exports WHERE name=? ORDER BY id DESC LIMIT 1',(n,)).fetchone(); status='Not exported' if not last else ('Up to date' if last[0]==digest(h,r) else 'Pending changes'); pending+=status!='Up to date'; items.append((n,[n,len(r),status]))
        for widget,v in zip(self.metrics,[len(rr),sum(a for _,_,a in rr),len(items),pending]):widget.config(text=str(v))
        self.fill(self.dt,['List','Records','Export status'],items)
    # 選択した保存済みリストを設計画面で開く。
    def open_dashboard_list(self,event=None):
        sel=self.dt.selection()
        if sel:self.saved.set(sel[0]); self.load_view(); self.tabs.select(self.views)
    # 新規リスト用に項目選択、抽出条件、採番設定を初期化する。
    def new_view(self):
        self.numbering={}; self.sort_specs=[]; self.name.set('New List'); self.saved.set(''); self.set_columns(fields()); self.filters=[]; self.logic.set('AND'); self.active.set(True); self.update_filter_summary(); self.refresh_view(); self.tabs.select(self.views)
    # 現在の管理項目から選択用チェックボックスを再構築する。
    def reset_fields(self):
        for w in self.checkframe.winfo_children():w.destroy()
        self.checkvars={}
        for h in fields():
            v=tk.BooleanVar(value=True); self.checkvars[h]=v; ttk.Checkbutton(self.checkframe,text=h,variable=v,command=lambda h=h:self.toggle_column(h)).pack(anchor='w')
        self.set_columns(fields()); self.filters=[]; self.update_filter_summary()
    # 指定された表示列とチェック状態を同期する。
    def set_columns(self,cols):
        self.order=[h for h in cols if h in self.checkvars]
        for h,v in self.checkvars.items():v.set(h in self.order)
        self.update_order()
    # 選択した列の順番を一覧に表示する。
    def update_order(self):
        self.orderbox.delete(0,'end')
        for h in self.order:self.orderbox.insert('end',h)
    # チェック状態に応じて表示列を追加・除外する。
    def toggle_column(self,h):
        if self.checkvars[h].get():
            if h not in self.order:self.order.append(h)
        elif h in self.order:self.order.remove(h)
        self.update_order(); self.refresh_view()
    # 選択中の列を上下に移動してプレビューを更新する。
    def move_column(self,step):
        sel=self.orderbox.curselection()
        if not sel:return
        i=sel[0]; j=i+step
        if 0<=j<len(self.order):self.order[i],self.order[j]=self.order[j],self.order[i]; self.update_order(); self.orderbox.selection_set(j); self.refresh_view()
    # 現在の抽出条件を読みやすい文字列で表示する。
    def update_filter_summary(self):
        self.filter_summary.config(text=(' '+self.logic.get()+' ').join(x['field']+' = '+x['value'] for x in self.filters) or 'No filters')
    # 通し番号と最大2つの並び替え条件を設定する画面を開く。
    def edit_numbering(self):
        w=tk.Toplevel(self); w.title('Numbering & Sorting'); w.transient(self); w.grab_set(); w.resizable(False,False)
        p=ttk.Frame(w,padding=18); p.pack(fill='both',expand=True)
        n=self.numbering; enabled=tk.BooleanVar(value=n.get('enabled',False)); heading=tk.StringVar(value=n.get('heading','No.')); start=tk.StringVar(value=str(n.get('start',1))); fmt=tk.StringVar(value={1:'1, 2, 3',2:'01, 02, 03',3:'001, 002, 003'}.get(n.get('width',1),'1, 2, 3'))
        ttk.Label(p,text='Sequential numbering',font=('Segoe UI',14,'bold')).grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,8))
        ttk.Checkbutton(p,text='Include sequential numbering',variable=enabled).grid(row=1,column=0,columnspan=2,sticky='w')
        for j,(label,var) in enumerate([('Column name',heading),('Start from',start),('Number format',fmt)],2):
            ttk.Label(p,text=label).grid(row=j,column=0,sticky='w',pady=5)
            widget=ttk.Combobox(p,textvariable=var,values=['1, 2, 3','01, 02, 03','001, 002, 003'],state='readonly') if j==4 else ttk.Entry(p,textvariable=var)
            widget.grid(row=j,column=1,sticky='ew',padx=(12,0))
        ttk.Label(p,text='Sorting (before numbering)',font=('Segoe UI',13,'bold')).grid(row=5,column=0,columnspan=2,sticky='w',pady=(16,5))
        sortvars=[]
        for j in range(2):
            spec=self.sort_specs[j] if j<len(self.sort_specs) else {}; f=tk.StringVar(value=spec.get('field','')); direction=tk.StringVar(value='Descending' if spec.get('descending') else 'Ascending'); sortvars.append((f,direction))
            ttk.Label(p,text=['Primary sort','Secondary sort'][j]).grid(row=6+j*2,column=0,sticky='w',pady=4)
            ttk.Combobox(p,textvariable=f,values=['']+fields(),state='readonly').grid(row=6+j*2,column=1,sticky='ew',padx=(12,0))
            ttk.Combobox(p,textvariable=direction,values=['Ascending','Descending'],state='readonly').grid(row=7+j*2,column=1,sticky='ew',padx=(12,0))
        ttk.Label(p,text='Numbers are recalculated after filtering and sorting.\nBlank sort values appear last. Save List to keep these settings.').grid(row=10,column=0,columnspan=2,sticky='w',pady=12)
        # 開始番号、列名、並び替え条件を検証し、画面に反映する。
        def apply():
            try:
                num=int(start.get()) if enabled.get() else 1
                if not 0<=num<=999999999:raise ValueError('Start number must be between 0 and 999999999.')
                h=heading.get().strip() or 'No.'
                if enabled.get() and any(h.casefold()==x.casefold() for x in fields()):raise ValueError('Number column name must differ from master field names.')
                specs=[dict(field=f.get(),descending=d.get()=='Descending') for f,d in sortvars if f.get()]
                if len({x['field'] for x in specs})!=len(specs):raise ValueError('Select different sort fields.')
            except ValueError as e:messagebox.showerror('Settings',str(e),parent=w);return
            self.numbering=dict(enabled=enabled.get(),heading=h,start=num,width={'1, 2, 3':1,'01, 02, 03':2,'001, 002, 003':3}[fmt.get()]); self.sort_specs=specs; self.refresh_view(); w.destroy()
        bar=ttk.Frame(p); bar.grid(row=11,column=0,columnspan=2,sticky='e'); ttk.Button(bar,text='Cancel',command=w.destroy).pack(side='left',padx=5); ttk.Button(bar,text='Apply',command=apply).pack(side='left')
    # AND・ORによる複数の抽出条件を編集する画面を開く。
    def edit_filters(self):
        w=tk.Toplevel(self); w.title('Filter conditions'); w.transient(self); w.grab_set(); panel=ttk.Frame(w,padding=15); panel.pack(fill='both',expand=True)
        logic=tk.StringVar(value=self.logic.get()); ttk.Label(panel,text='Match conditions').pack(anchor='w'); ttk.Combobox(panel,textvariable=logic,values=['AND','OR'],state='readonly').pack(fill='x'); rows=[]; area=ttk.Frame(panel); area.pack(fill='both',expand=True)
        # 抽出条件の入力行を追加する。
        def add(f='',v=''):
            row=ttk.Frame(area); row.pack(fill='x',pady=3); fv=tk.StringVar(value=f); vv=tk.StringVar(value=v); cb=ttk.Combobox(row,textvariable=fv,values=fields(),state='readonly',width=20); cb.pack(side='left'); val=ttk.Combobox(row,textvariable=vv,width=25); val.pack(side='left'); item=(fv,vv,row); rows.append(item)
            # 選択した管理項目の既存値を候補として表示する。
            def options(*_):val['values']=sorted({d.get(fv.get(),'') for _,d,_ in records()})
            cb.bind('<<ComboboxSelected>>',options); options(); ttk.Button(row,text='Remove',command=lambda:(rows.remove(item),row.destroy())).pack(side='left')
        for x in self.filters:add(x['field'],x['value'])
        if not rows:add()
        ttk.Button(panel,text='Add condition',command=add).pack(anchor='w')
        # 入力された抽出条件とAND・OR設定を適用する。
        def apply():
            self.filters=[dict(field=f.get(),value=v.get()) for f,v,_ in rows if f.get()]; self.logic.set(logic.get()); self.update_filter_summary(); self.refresh_view(); w.destroy()
        bar=ttk.Frame(panel); bar.pack(fill='x'); ttk.Button(bar,text='Cancel',command=w.destroy).pack(side='right'); ttk.Button(bar,text='Apply',command=apply).pack(side='right')
    # 初回のみExcelのアクティブシートを読み込み、項目名とデータをDBに登録する。
    def import_excel(self):
        if not self.can_edit(): return
        if fields(): messagebox.showinfo('Import','Initial import only. Existing database is protected.'); return
        path=filedialog.askopenfilename(filetypes=[('Excel workbook','*.xlsx')]);
        if not path:return
        try:
            wb=load_workbook(path,read_only=True,data_only=True)
            try: rows=list(wb.active.values)
            finally: wb.close()
            if not rows:raise ValueError('Empty sheet')
            headers=[value(x).strip() for x in rows[0]]
            if not all(headers) or len(set(headers))!=len(headers):raise ValueError('Headers must be non-empty and unique.')
            data=[dict(zip(headers,map(value,r))) for r in rows[1:] if any(x is not None for x in r)]
            if not messagebox.askyesno('Confirm import',f'Import {len(data)} records from the active worksheet?'):return
            with db:
                db.execute('INSERT INTO settings VALUES (?,?)',('fields',json.dumps(headers,ensure_ascii=False)))
                db.executemany('INSERT INTO records VALUES (?,?,1)',[(uuid.uuid4().hex,json.dumps(r,ensure_ascii=False)) for r in data])
            with db: audit('Import',after={'count':len(data)})
            self.reset_fields(); self.refresh_master(); self.refresh_view(); self.refresh_fields()
        except Exception as e:messagebox.showerror('Import failed',str(e))
    # 検索語と有効・無効の条件を適用してマスター一覧を更新する。
    def refresh_master(self):
        f=fields(); q=self.search.get().casefold(); rows=[(i,[d.get(h,'') for h in f]+['Active' if a else 'Inactive']) for i,d,a in records() if (not q or q in ' '.join(d.values()).casefold()) and (self.master_filter.get()=='All' or (self.master_filter.get()=='Active')==bool(a))]; self.fill(self.mt,f+['Record status'],rows); self.status.config(text=f'{len(rows)} displayed | Database: {ROOT}')
    # 選択されたレコードの編集画面を開く。
    def edit_selected(self):
        s=self.mt.selection();
        if s:self.edit(s[0])
    # 管理項目の入力ルールに応じて新規登録・編集フォームを生成する。
    def edit(self,i=None):
        if not self.can_edit(): return
        f=fields()
        if not f:messagebox.showinfo('Master Data','Import an Excel workbook first.');return
        old=next((d for k,d,a in records() if k==i),{}); w=tk.Toplevel(self); w.title('Record details'); w.geometry('540x500'); w.transient(self); w.grab_set()
        outer=ttk.Frame(w); outer.pack(fill='both',expand=True,padx=12,pady=12); canvas=tk.Canvas(outer,highlightthickness=0); sb=ttk.Scrollbar(outer,command=canvas.yview); canvas.configure(yscrollcommand=sb.set); sb.pack(side='right',fill='y'); canvas.pack(side='left',fill='both',expand=True); inner=ttk.Frame(canvas); win=canvas.create_window((0,0),window=inner,anchor='nw'); inner.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all'))); canvas.bind('<Configure>',lambda e:canvas.itemconfigure(win,width=e.width)); entries={}
        for h in f:
            rule=field_rules().get(h,{})
            ttk.Label(inner,text=h+(' *' if rule.get('required') else '')+(' (YYYY-MM-DD)' if rule.get('type')=='Date' else '')).pack(anchor='w',pady=(6,0)); v=tk.StringVar(value=old.get(h,''))
            if rule.get('type')=='Choice': ttk.Combobox(inner,textvariable=v,values=rule.get('choices',[]),state='readonly').pack(fill='x')
            else: ttk.Entry(inner,textvariable=v).pack(fill='x')
            entries[h]=v
        # 入力値を検証して新規登録または更新し、変更履歴を保存する。
        def save():
            d={h:v.get() for h,v in entries.items()}
            if not any(v.strip() for v in d.values()):messagebox.showerror('Invalid record','Enter at least one value.',parent=w);return
            try: self.validate_record(d,i)
            except ValueError as e: messagebox.showerror('Invalid record',str(e),parent=w); return
            with db:
                if i:
                    db.execute('UPDATE records SET data=? WHERE id=?',(json.dumps(d,ensure_ascii=False),i)); audit('Edit',i,old,d)
                else:
                    rid=uuid.uuid4().hex; db.execute('INSERT INTO records VALUES (?,?,1)',(rid,json.dumps(d,ensure_ascii=False))); audit('Add',rid,None,d)
            w.destroy(); self.refresh_master(); self.refresh_view()
        ttk.Button(w,text='Save Record',command=save).pack(pady=8)
    # 選択したレコードの有効・無効を切り替え、履歴と一覧を更新する。
    def toggle(self):
        if not self.can_edit(): return
        s=self.mt.selection()
        if s and messagebox.askyesno('Confirm','Change active status for selected record(s)?'):
            with db:
                for i,d,a in records():
                    if i in s: db.execute('UPDATE records SET active=1-active WHERE id=?',(i,)); audit('Deactivate' if a else 'Reactivate',i,{'data':d,'active':a},{'data':d,'active':1-a})
            self.refresh_master(); self.refresh_view()
    # バックアップ・復元・初期化と変更履歴の画面を構築する。
    def build_protection(self):
        tab=ttk.Frame(self.tabs,padding=12); self.tabs.add(tab,text='Data Protection')
        bar=ttk.Frame(tab); bar.pack(fill='x',pady=5)
        for label,fn in [('Backup Database',self.manual_backup),('Restore Database',self.restore_database),('Reset All Data',self.reset_data),('Refresh History',self.refresh_audit)]:
            ttk.Button(bar,text=label,command=fn).pack(side='left',padx=3)
        ttk.Label(tab,text='Backups and history may contain personal data. Existing Excel files are never changed.').pack(anchor='w',pady=8)
        self.at=self.tree(tab); self.at.bind('<Double-1>',self.audit_detail); self.refresh_audit()
        self.tabs.bind('<<NotebookTabChanged>>',lambda e:self.refresh_audit(),add='+')
    # 監査履歴をDBから読み込んで表示する。
    def refresh_audit(self):
        if not hasattr(self,'at'): return
        rows=[(str(i),[stamp.replace('T',' '),action,operator or '(legacy)',rid]) for i,stamp,action,operator,rid in db.execute('SELECT id,stamp,action,operator,record_id FROM audit ORDER BY id DESC')]
        self.fill(self.at,['Date / time','Action','Operator','Internal record ID'],rows)
    # 選択した履歴の変更前後の内容を表示する。
    def audit_detail(self,event=None):
        sel=self.at.selection()
        if not sel:return
        row=db.execute('SELECT before_data,after_data FROM audit WHERE id=?',(sel[0],)).fetchone()
        if not row:return
        w=tk.Toplevel(self); w.title('Change details'); w.geometry('650x480'); w.transient(self)
        text=tk.Text(w,wrap='word'); text.pack(fill='both',expand=True,padx=10,pady=10)
        for label,v in zip(['Before','After'],row): text.insert('end',label+'\n'+json.dumps(json.loads(v),ensure_ascii=False,indent=2)+'\n\n')
        text.configure(state='disabled')
    # 手動でDBのバックアップを作成し、保存先を通知する。
    def manual_backup(self):
        if not self.can_edit(): return
        try: p=backup_database(); messagebox.showinfo('Backup created',str(p),parent=self)
        except Exception as e: messagebox.showerror('Backup failed',str(e),parent=self)
    # 確認とバックアップの後、選択したレコードを削除し履歴を残す。
    def delete_records(self):
        if not self.can_edit(): return
        selected=set(self.mt.selection()); targets=[(i,d,a) for i,d,a in records() if i in selected]
        if not targets: messagebox.showinfo('Delete','Select record(s) first.',parent=self); return
        names='\n'.join(' | '.join(str(d.get(h,'')) for h in fields()[:2]) for _,d,_ in targets[:15])
        if not messagebox.askyesno('Delete records',f'Delete {len(targets)} record(s) from the master and live lists?\n\n{names}\n\nA backup and history will retain the data. Existing exports are unchanged.',parent=self):return
        try:
            p=backup_database()
            with db:
                for i,d,a in targets: audit('Delete',i,{'data':d,'active':a}); db.execute('DELETE FROM records WHERE id=?',(i,))
            self.refresh_master(); self.refresh_view(); self.refresh_audit(); messagebox.showinfo('Deleted',f'{len(targets)} record(s) deleted.\nBackup: {p}',parent=self)
        except Exception as e:messagebox.showerror('Delete failed',str(e),parent=self)
    # 復元や初期化後に画面の状態と各一覧を再読み込みする。
    def reload_all(self):
        self.search.set(''); self.master_filter.set('All'); self.refresh_saved(); self.new_view(); self.reset_fields(); self.refresh_master(); self.refresh_view(); self.refresh_fields(); self.refresh_history(); self.refresh_audit(); self.tabs.select(self.master_tab)
    # RESETの入力確認とバックアップの後、DB内のデータと設定を初期化する。
    def reset_data(self):
        if not self.can_edit(): return
        from tkinter import simpledialog
        token=simpledialog.askstring('Reset all data','This clears records, fields, saved lists and in-app histories. A backup is mandatory. Excel files remain unchanged.\nType RESET to continue:',parent=self)
        if token!='RESET':return
        try:
            p=backup_database()
            with db:
                for table in ['records','settings','views','exports','audit']:db.execute('DELETE FROM '+table)
                audit('Reset',after={'backup':str(p)})
            self.reload_all(); messagebox.showinfo('Reset complete',f'You can import a new master.\nBackup: {p}',parent=self)
        except Exception as e:messagebox.showerror('Reset failed',str(e),parent=self)
    # バックアップの整合性と形式を確認し、現DBを退避してから復元する。
    def restore_database(self):
        if not self.can_edit(): return
        path=filedialog.askopenfilename(parent=self,initialdir=ROOT,filetypes=[('SQLite backup','*.sqlite3'),('All files','*.*')])
        if not path:return
        if Path(path).resolve()==(ROOT/'masterlist.sqlite3').resolve():messagebox.showerror('Restore','Select a backup, not the live database.',parent=self);return
        src=None
        try:
            src=sqlite3.connect(Path(path).resolve().as_uri()+'?mode=ro',uri=True)
            if src.execute('PRAGMA integrity_check').fetchone()[0]!='ok':raise ValueError('Database integrity check failed.')
            required={'settings':{'key','value'},'records':{'id','data','active'},'views':{'name','config'},'exports':{'id','name','path','stamp','count','digest','snapshot'}}
            for table,cols in required.items():
                if not cols.issubset({r[1] for r in src.execute('PRAGMA table_info('+table+')')}):raise ValueError('Not a compatible MasterList backup.')
            for table,col in [('settings','value'),('records','data'),('views','config')]:
                for (v,) in src.execute('SELECT '+col+' FROM '+table):json.loads(v)
            if not messagebox.askyesno('Restore database','Replace the current database with this backup? Current data will be backed up first. Excel files are unchanged.',parent=self):return
            p=backup_database(); src.backup(db); init_db(db)
            with db:
                db.execute('CREATE TABLE IF NOT EXISTS audit (id INTEGER PRIMARY KEY, stamp TEXT, action TEXT, record_id TEXT, before_data TEXT, after_data TEXT)'); audit('Restore',after={'source':path,'previous_backup':str(p)})
            self.reload_all(); messagebox.showinfo('Restore complete',f'Previous database saved: {p}',parent=self)
        except Exception as e:messagebox.showerror('Restore failed',str(e),parent=self)
        finally:
            if src is not None:src.close()
    # 現在のリスト設定を保存可能な辞書にまとめる。
    def config(self):return dict(columns=list(self.order),active=self.active.get(),field='',value='',filters=list(self.filters),logic=self.logic.get(),numbering=dict(self.numbering),sort=list(self.sort_specs))
    # 現在のリスト設定に基づく出力データを取得する。
    def output(self): return output_config(self.config())
    # 派生リストのプレビューと前回出力との差分状態を更新する。
    def refresh_view(self):
        h,r=self.output(); self.fill(self.vt,h,r)
        last=db.execute('SELECT digest FROM exports WHERE name=? ORDER BY id DESC LIMIT 1',(self.name.get().strip(),)).fetchone()
        status='Not exported' if not last else ('Up to date' if last[0]==digest(h,r) else 'Pending changes')
        self.vstatus.config(text=f'{len(r)} records | Live view | {status}'); self.refresh_dashboard()
    # 保存済みリストの名前を選択欄に読み込む。
    def refresh_saved(self):self.saved['values']=[r[0] for r in db.execute('SELECT name FROM views ORDER BY name')]
    # リストの構成・抽出・採番設定をDBに保存する。Excelは変更しない。
    def save_view(self):
        if not self.can_edit(): return
        n=self.name.get().strip(); c=self.config()
        if not n or not c['columns']:messagebox.showerror('List','Enter a name and select fields.');return
        if db.execute('SELECT 1 FROM views WHERE name=?',(n,)).fetchone() and not messagebox.askyesno('Confirm','Replace existing list settings?'):return
        with db:db.execute('INSERT OR REPLACE INTO views VALUES (?,?)',(n,json.dumps(c,ensure_ascii=False)))
        self.refresh_saved(); self.saved.set(n); self.refresh_view()
    # 保存済みリストの設定を読み込み、画面に反映する。
    def load_view(self,event=None):
        n=self.saved.get(); r=db.execute('SELECT config FROM views WHERE name=?',(n,)).fetchone()
        if not r:return
        c=json.loads(r[0]); self.numbering=c.get('numbering',{}); self.sort_specs=c.get('sort',[]); self.name.set(n); self.set_columns(c['columns']); self.active.set(c['active']); self.filters=c.get('filters',[dict(field=c['field'],value=c['value'])] if c.get('field') else []); self.logic.set(c.get('logic','AND')); self.update_filter_summary(); self.refresh_view()
    # Excel出力履歴を新しい順に表示する。
    def refresh_history(self):
        if not hasattr(self,'ht'): return
        rows=[(str(i),[stamp,n,count,p]) for i,n,p,stamp,count in db.execute('SELECT id,name,path,stamp,count FROM exports ORDER BY id DESC')]
        self.fill(self.ht,['Exported at','List','Records','File path'],rows)
        self.ht.column('3',width=460)
    # 選択した出力ファイル・保存先を開くか、パスをコピーする。
    def open_history(self,mode):
        sel=self.ht.selection()
        if not sel: messagebox.showinfo('Export History','Select an export first.'); return
        row=db.execute('SELECT path FROM exports WHERE id=?',(sel[0],)).fetchone()
        if not row:return
        p=Path(row[0])
        if mode=='copy': self.clipboard_clear(); self.clipboard_append(str(p)); return
        if mode=='folder': p=p.parent
        if not p.exists(): messagebox.showerror('File not found',str(p)); return
        try:
            if os.name=='nt': os.startfile(str(p))
            else: subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open',str(p)])
        except OSError as e:messagebox.showerror('Open failed',str(e))
    # 必須・日付・数値・選択肢・一意性の入力ルールを検証する。
    def validate_record(self,d,i=None,rules=None):
        from decimal import Decimal, InvalidOperation
        rules=field_rules() if rules is None else rules
        for h,rule in rules.items():
            v=d.get(h,'').strip(); typ=rule.get('type','Text')
            if not v:
                if rule.get('required'):raise ValueError(h+' is required.')
                continue
            if typ=='Date':
                try:
                    if date.fromisoformat(v).isoformat()!=v:raise ValueError()
                except ValueError:raise ValueError(h+': use YYYY-MM-DD.')
            if typ=='Number':
                try:
                    if not Decimal(v).is_finite():raise InvalidOperation()
                except InvalidOperation:raise ValueError(h+': enter a finite number.')
            if typ=='Choice' and v not in rule.get('choices',[]):raise ValueError(h+': select a valid option.')
            if rule.get('unique') and any(k!=i and other.get(h,'').strip().casefold()==v.casefold() for k,other,a in records()):raise ValueError(h+': duplicate value.')
    # 管理項目と各入力ルールを一覧に表示する。
    def refresh_fields(self):
        rules=field_rules(); self.fill(self.ft,['Field','Type','Required','Unique','Options'],[(str(j),[h,rules.get(h,{}).get('type','Text'),'Yes' if rules.get(h,{}).get('required') else 'No','Yes' if rules.get(h,{}).get('unique') else 'No',', '.join(rules.get(h,{}).get('choices',[]))]) for j,h in enumerate(fields())])
    # 選択した管理項目の設定画面を開く。
    def edit_field(self):
        sel=self.ft.selection()
        if sel:self.field_dialog(fields()[int(sel[0])])
    # 項目名、入力形式、必須・重複制限などの設定画面を生成する。
    def field_dialog(self,old=None):
        if not self.can_edit(): return
        rule=field_rules().get(old,{})
        w=tk.Toplevel(self); w.title('Field settings'); w.geometry('480x390'); w.transient(self); w.grab_set()
        panel=ttk.Frame(w,padding=16); panel.pack(fill='both',expand=True)
        name=tk.StringVar(value=old or ''); typ=tk.StringVar(value=rule.get('type','Text')); required=tk.BooleanVar(value=rule.get('required',False)); unique=tk.BooleanVar(value=rule.get('unique',False)); choices=tk.StringVar(value=', '.join(rule.get('choices',[])))
        ttk.Label(panel,text='Field name').pack(anchor='w'); ttk.Entry(panel,textvariable=name).pack(fill='x')
        ttk.Label(panel,text='Input type').pack(anchor='w',pady=(10,0)); ttk.Combobox(panel,textvariable=typ,values=['Text','Date','Number','Choice'],state='readonly').pack(fill='x')
        ttk.Label(panel,text='Choice options (comma separated)').pack(anchor='w',pady=(10,0)); ttk.Entry(panel,textvariable=choices).pack(fill='x')
        ttk.Checkbutton(panel,text='Required',variable=required).pack(anchor='w'); ttk.Checkbutton(panel,text='Unique (e.g. Staff ID)',variable=unique).pack(anchor='w')
        # 項目名と入力ルールを検証し、既存データと矛盾しない場合に保存する。
        def save():
            h=name.get().strip(); f=fields()
            if not h or any(x.casefold()==h.casefold() and x!=old for x in f) or h.casefold()=='record status':messagebox.showerror('Field','Choose a unique field name.',parent=w);return
            if any(json.loads(c).get('numbering',{}).get('enabled') and json.loads(c)['numbering'].get('heading','No.').casefold()==h.casefold() for _,c in db.execute('SELECT name,config FROM views')) or (self.numbering.get('enabled') and self.numbering.get('heading','No.').casefold()==h.casefold()):messagebox.showerror('Field','Name conflicts with a numbering column.',parent=w);return
            opts=list(dict.fromkeys(x.strip() for x in choices.get().split(',') if x.strip()))
            if typ.get()=='Choice' and not opts:messagebox.showerror('Field','Enter choice options.',parent=w);return
            newrule=dict(type=typ.get(),required=required.get(),unique=unique.get(),choices=opts)
            # Existing values are preserved; reject incompatible rules instead of silently changing data.
            try:
                seen=set()
                for i,d,a in records():
                    v=d.get(old or h,''); self.validate_record({h:v},i,{h:{**newrule,'unique':False}})
                    if unique.get() and v.strip():
                        key=v.strip().casefold()
                        if key in seen:raise ValueError('Existing values contain duplicates.')
                        seen.add(key)
            except ValueError as e:messagebox.showerror('Existing data',str(e),parent=w);return
            self.change_field(old,h,newrule); w.destroy()
        ttk.Button(panel,text='Use existing values',command=lambda:choices.set(', '.join(sorted({d.get(old,'') for _,d,_ in records() if d.get(old,'')})))).pack(anchor='w'); ttk.Button(panel,text='Save Field',command=save).pack(anchor='e',pady=14)
    # 保存済みリストでの使用状況を確認し、項目削除の確認を行う。
    def delete_field(self):
        if not self.can_edit(): return
        sel=self.ft.selection()
        if not sel:return
        h=fields()[int(sel[0])]
        if len(fields())==1:messagebox.showerror('Field','Keep at least one field.');return
        for n,c in db.execute('SELECT name,config FROM views'):
            c=json.loads(c)
            if h in c['columns'] or c.get('field')==h or any(x['field']==h for x in c.get('filters',[])+c.get('sort',[])):messagebox.showerror('Field',f'Remove this field from saved list {n} first.');return
        if messagebox.askyesno('Delete field',f'Delete {h} and its values from all records? A database backup will be created.'):
            self.change_field(h,None,None)
    # DBを退避してから項目や既存レコード、保存済みリスト設定を更新する。
    def change_field(self,old,new,rule):
        f=fields(); rules=field_rules()
        backup=ROOT/('backup_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'.sqlite3')
        with sqlite3.connect(backup) as dest: db.backup(dest)
        with db:
            if old:
                f=[new if x==old else x for x in f if x!=old or new is not None]; rules.pop(old,None)
                for i,d,a in records():
                    v=d.pop(old,'')
                    if new:d[new]=v
                    db.execute('UPDATE records SET data=? WHERE id=?',(json.dumps(d,ensure_ascii=False),i))
                for n,c in list(db.execute('SELECT name,config FROM views')):
                    c=json.loads(c); c['columns']=[new if x==old else x for x in c['columns'] if x!=old or new is not None]
                    if c.get('field')==old:c['field']=new or ''
                    for x in c.get('filters',[])+c.get('sort',[]):
                        if x['field']==old:x['field']=new or ''
                    db.execute('UPDATE views SET config=? WHERE name=?',(json.dumps(c,ensure_ascii=False),n))
            elif new:f.append(new)
            if new:rules[new]=rule
            for k,v in [('fields',f),('field_rules',rules)]:db.execute('INSERT OR REPLACE INTO settings VALUES (?,?)',(k,json.dumps(v,ensure_ascii=False)))
        self.sort_specs=[{**x,'field':new if x['field']==old else x['field']} for x in self.sort_specs if x['field']!=old or new]; self.reset_fields(); self.refresh_master(); self.refresh_view(); self.refresh_fields()
    # 現在表示しているリストの出力確認画面を開く。
    def export(self):
        if not self.can_edit(): return
        h,r=self.output(); n=self.name.get().strip() or 'List'
        if not h: messagebox.showerror('Export','Select at least one field.'); return
        self.review([(n,h,r)])
    # 保存済みリストをすべて生成し、一括出力の確認画面を開く。
    def export_all(self):
        if not self.can_edit(): return
        items=[(n,*output_config(json.loads(c))) for n,c in db.execute('SELECT name,config FROM views ORDER BY name')]
        if not items: messagebox.showinfo('Export','Save a list first.'); return
        self.review(items)
    # 出力先、命名方法、データと差分の確認画面を構築する。
    def review(self,items):
        w=tk.Toplevel(self); w.title('Review & Export'); w.geometry('900x620'); w.transient(self); w.grab_set()
        panel=ttk.Frame(w,padding=12); panel.pack(fill='both',expand=True)
        folder=tk.StringVar(value=str(Path.home()/'MasterListExports')); mode=tk.StringVar(value='Date'); chosen=tk.StringVar(value=items[0][0]); names={n:tk.StringVar() for n,h,r in items}
        ttk.Label(panel,text='Review output — existing files will never be overwritten',font=('Segoe UI',13,'bold')).pack(anchor='w')
        bar=ttk.Frame(panel); bar.pack(fill='x',pady=5); ttk.Entry(bar,textvariable=folder).pack(side='left',fill='x',expand=True)
        # 出力先フォルダを選択する。
        def browse():
            p=filedialog.askdirectory(parent=w)
            if p: folder.set(p)
        ttk.Button(bar,text='Browse',command=browse).pack(side='left')
        bar=ttk.Frame(panel); bar.pack(fill='x'); ttk.Label(bar,text='Naming:').pack(side='left')
        cb=ttk.Combobox(bar,textvariable=mode,values=['Date','Version','Custom'],state='readonly',width=12); cb.pack(side='left')
        selector=ttk.Combobox(bar,textvariable=chosen,values=[n for n,h,r in items],state='readonly'); selector.pack(side='left',padx=8)
        entry=ttk.Entry(panel); entry.pack(fill='x',pady=5)
        summary=ttk.Label(panel); summary.pack(anchor='w'); preview=self.tree(panel)
        # 既存ファイルと重複しない日付付き・連番付きの名前を生成する。
        def propose(n,used):
            base=safe_name(n); root=Path(folder.get()); m=mode.get()
            if m=='Version':
                i=1
                while (root/f'{base}_v{i:03}.xlsx').exists() or f'{base}_v{i:03}.xlsx'.casefold() in used: i+=1
                return f'{base}_v{i:03}.xlsx'
            base+=datetime.now().strftime('_%Y%m%d'); candidate=base+'.xlsx'; i=2
            while (root/candidate).exists() or candidate.casefold() in used: candidate=f'{base}_{i:02}.xlsx'; i+=1
            return candidate
        # 選択中のリストを表示し、前回出力との追加・削除・変更件数を集計する。
        def refresh(*_):
            n=chosen.get(); _,h,r=next(x for x in items if x[0]==n); entry.configure(textvariable=names[n]); self.fill(preview,h,r)
            last=db.execute('SELECT snapshot FROM exports WHERE name=? ORDER BY id DESC LIMIT 1',(n,)).fetchone()
            detail='First export — no previous snapshot'
            if last:
                oh,orr=json.loads(last[0]); old=dict(orr); new=dict(r); detail=f'Added {len(new.keys()-old.keys())} | Removed {len(old.keys()-new.keys())} | Changed {sum(old[k]!=new[k] or oh!=h for k in old.keys() & new.keys())}'
            summary.configure(text=f'{len(r)} records | {detail}')
        # 命名方法や出力先の変更に応じてファイル名を再計算する。
        def rename(*_):
            if mode.get()!='Custom':
                used=set()
                for n,h,r in items:
                    x=propose(n,used); names[n].set(x); used.add(x.casefold())
            refresh()
            entry.configure(state='normal' if mode.get()=='Custom' else 'readonly')
        cb.bind('<<ComboboxSelected>>',rename); selector.bind('<<ComboboxSelected>>',refresh); folder.trace_add('write',rename)
        # 出力先と名前を検証し、承認後に新規ファイルを保存して結果を通知する。
        def publish():
            paths=[]; used=set()
            try:
                if not folder.get().strip(): raise ValueError('Select an export folder.')
                root=Path(folder.get()).expanduser().resolve()
                for n,h,r in items:
                    fn=names[n].get().strip()
                    if not fn.lower().endswith('.xlsx'): fn+='.xlsx'
                    if safe_name(fn)!=fn or fn.casefold() in used or not fn[:-5].strip(): raise ValueError('Invalid or duplicate filename: '+fn)
                    used.add(fn.casefold()); p=root/fn
                    if p.exists(): raise FileExistsError('File already exists: '+str(p))
                    paths.append((n,h,r,p))
                if not messagebox.askyesno('Confirm export',f'Create {len(paths)} new file(s)? No existing files will be replaced.\n\n'+ '\n'.join(str(x[3]) for x in paths),parent=w): return
                root.mkdir(parents=True,exist_ok=True)
            except Exception as e: messagebox.showerror('Export',str(e),parent=w); return
            ok=0; errors=[]
            for n,h,r,p in paths:
                try: write_export(n,h,r,p); ok+=1
                except Exception as e: errors.append(f'{n}: {e}')
            self.refresh_history(); self.refresh_view()
            if errors: messagebox.showwarning('Export result',f'{ok}/{len(paths)} exported.\n'+'\n'.join(errors),parent=w)
            else:
                if messagebox.askyesno('Export result',f'{ok} new file(s) saved. Open folder?',parent=w):
                    try:
                        if os.name=='nt':os.startfile(str(root))
                        else:subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open',str(root)])
                    except OSError as e:messagebox.showerror('Open folder',str(e),parent=w)
                w.destroy()
        footer=ttk.Frame(panel); footer.pack(side='bottom',fill='x'); ttk.Button(footer,text='Cancel',command=w.destroy).pack(side='right'); ttk.Button(footer,text='Confirm & Export',command=publish).pack(side='right',padx=6)
        rename()

if __name__=='__main__':
    if choose_workspace():
        db=open_database()
        try:
            app=App(); app.mainloop()
        finally:
            db.close()
            if READ_ONLY: shutil.rmtree(ROOT,ignore_errors=True)
