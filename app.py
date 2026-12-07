from pathlib import Path
import sys, threading, queue, math, traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog, colorchooser
from functools import lru_cache
import numpy as np
from PIL import Image, ImageDraw, ImageTk
from metrics import metrics, raw_analysis, METRICS, PROTOCOLS, METAL_PROTOCOLS, CURRENT_UNITS, TIME_UNITS, CAPACITY_UNITS
from ai_diagnosis import diagnose, load_key, save_key, delete_key, DEFAULT_MODEL
from matplotlib.figure import Figure
from matplotlib import rcParams
from matplotlib import font_manager
from openpyxl.utils import get_column_letter
import os
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from plot_core import inspect, read_curves
from time_units import OPTIONS, FACTORS, TIME_MODES, CUSTOM, RAW, CAPACITY, suggest, axis_label, is_time
from preview_nav import PreviewToolbar, PreviewNavigation
from cell_analysis import analyze, parse_cycles, filter_curves, before_short_cycles
from dataclasses import dataclass
from plot_core import Curve, Result
import origin_bridge

BG='#181b22'; PANEL='#232832'; INK='#f1f3f8'; MUTED='#b9c3d3'; ACCENT='#536fd1'; FIELD='#303747'; EDGE='#454f63'
BASE=Path(__file__).resolve().parent
COLORS=['#4266b3','#c65c4a','#208a80','#8058aa','#c18b32','#577c96','#a9517c','#6e883a']
if sys.platform=='win32':
    rcParams['font.family']=['Malgun Gothic','DejaVu Sans']
else:
    rcParams['font.family']=['NanumGothic','DejaVu Sans']
rcParams['axes.unicode_minus']=False
MODES={'연속 데이터':'continuous','X 감소 시 분리':'reset','전류 방향으로 분리 (Rest 제외)':'current'}

@lru_cache(maxsize=4)
def cached_curves(stamp,args):return read_curves(*args)
@lru_cache(maxsize=8)
def cached_analysis(stamp,path,sheet,header,mapping,thresholds,short,protocol,polarity,area,enabled):
    h,d,w,hd=thresholds[:4]; noise,jumps=thresholds[4:] if len(thresholds)>4 else (5.,3)
    raw=raw_analysis(stamp,path,sheet,header,mapping[0],mapping[1],mapping[5],mapping[2],mapping[8] if len(mapping)>8 else None); a=analyze(path,sheet,header,*mapping[:5],h,d,w,short=short,hard_drop_pct=hd,raw_array=raw[:,[0,1,3]],noise_mv=noise,noise_jumps=jumps)
    a.metrics=metrics(path,sheet,header,mapping,a,protocol,polarity,area,enabled,raw=raw) if enabled else []
    a.short_enabled=short;a.protocol=protocol
    return a

def preview_xy(c,budget):
    # Retain first/last and min/max per bucket, original sequence, no interpolation.
    n=len(c.x)
    if n<=budget:return c.x,c.y
    x=np.asarray(c.x);y=np.asarray(c.y); size=max(1,math.ceil(n/max(1,budget//2)));idx=[0,n-1]
    for f in range(0,n,size):
        q=y[f:f+size];idx.extend((f+int(q.argmin()),f+int(q.argmax())))
    idx=np.unique(idx);return x[idx],y[idx]

class App:
    def __init__(self, root):
        self.root=root; root.title('Origin Plot Assistant  |  v0.7'); root.geometry('1380x900'); root.minsize(1050,700); root.configure(bg=BG)
        self.apply_icon(); self.sources=[]; self.source_styles=[]; self.single_style=(COLORS[0],1.0); self.bundle_styles=[]; self.legend_on=tk.BooleanVar(value=True); self.group_on=tk.BooleanVar(value=True); self.last_bundle=None; self.full_bundle=None; self.last_settings=None; self.last_flags=None; self.pending_cycle=None; self.cycle_vars={}; self.cycle_ids=(); self.ai_summary=""; self.ai_busy=False; self.render_revision=0; self.analysis_pending=None; self.analysis_dirty=False; self.open_cycles_after=False
        self.path=None; self.labels=[]; self.names=[]; self.result=None; self.preview_key=None; self.busy=False; self.events=queue.Queue(); self.app=None; self.xindex=None; self.yindices=set(); self.loaded_sheet=None; self.loaded_header=None
        style=ttk.Style(root); style.theme_use('clam'); font=('Malgun Gothic' if sys.platform=='win32' else 'NanumGothic',10)
        root.option_add('*Font',font); root.option_add('*TCombobox*Listbox.background',FIELD); root.option_add('*TCombobox*Listbox.foreground',INK); root.option_add('*TCombobox*Listbox.selectBackground',ACCENT); root.option_add('*TCombobox*Listbox.selectForeground','white')
        style.configure('.',font=font,background=BG,foreground=INK,fieldbackground=FIELD,troughcolor=BG,bordercolor=EDGE,lightcolor=EDGE,darkcolor=BG,arrowcolor=INK)
        for t in ('TFrame','TLabel'): style.configure(t,background=BG,foreground=INK)
        for t in ('Card.TFrame','Card.TLabel','Hint.TLabel','TLabelframe','TLabelframe.Label','TCheckbutton'): style.configure(t,background=PANEL,foreground=INK)
        style.configure('Hint.TLabel',foreground=MUTED,font=(font[0],9)); style.configure('TLabelframe.Label',font=(font[0],10,'bold'))
        style.configure('TButton',padding=(10,7),background=FIELD,foreground=INK,relief='raised',borderwidth=2,bordercolor=EDGE,lightcolor='#596578',darkcolor='#151921'); style.map('TButton',background=[('pressed','#252c3a'),('active','#404c60'),('disabled','#282d37')],foreground=[('disabled','#929dad')],relief=[('pressed','sunken'),('!pressed','raised')])
        style.configure('Primary.TButton',background=ACCENT,foreground='white',font=(font[0],11,'bold'),lightcolor='#8699ee',darkcolor='#334998'); style.map('Primary.TButton',background=[('pressed','#334998'),('active','#647fe0'),('disabled','#353d50')],foreground=[('disabled','#b9c3d3')])
        style.configure('Tool.TButton',padding=(8,5),font=(font[0],9,'bold')); style.configure('Selected.Tool.TButton',background='#465caa',foreground='white',relief='sunken'); style.map('Selected.Tool.TButton',background=[('active','#536ac0')])
        for t in ('TEntry','TCombobox'): style.configure(t,fieldbackground=FIELD,foreground=INK,insertcolor=INK,selectbackground=ACCENT,selectforeground='white'); style.map(t,fieldbackground=[('readonly',FIELD),('disabled','#282d37')],foreground=[('disabled','#929dad')])
        style.map('TCheckbutton',background=[('active',PANEL)],foreground=[('disabled','#929dad')],indicatorcolor=[('selected',ACCENT),('!selected',FIELD)])
        self.check_style(style)
        style.configure('Treeview',rowheight=25,background=FIELD,fieldbackground=FIELD,foreground=INK); style.configure('Treeview.Heading',font=(font[0],10,'bold'),background='#343e50',foreground=INK); style.map('Treeview',background=[('selected',ACCENT)],foreground=[('selected','white')]); style.map('Treeview.Heading',background=[('active','#414d61')])
        head=tk.Frame(root,bg='#10131a',padx=24,pady=14); head.pack(fill='x'); tk.Label(head,text='◈  Origin Plot Assistant',font=(font[0],20,'bold'),bg='#10131a',fg=INK).pack(side='left'); tk.Label(head,text='BATTERY FIGURES   /   v0.7   •   OriginPro 9',bg='#10131a',fg=MUTED,font=(font[0],10)).pack(side='right',padx=16)
        self.status=tk.StringVar(value='엑셀 파일을 선택하세요.'); self.connection=tk.StringVar(value='Origin 미연결')
        foot=ttk.Frame(root,padding=(20,8)); foot.pack(side='bottom',fill='x'); ttk.Label(foot,textvariable=self.status,wraplength=850).pack(side='left'); ttk.Label(foot,textvariable=self.connection).pack(side='right')
        body=ttk.Frame(root,padding=14); body.pack(fill='both',expand=True); body.columnconfigure(1,weight=1); body.rowconfigure(0,weight=1)
        leftshell=ttk.Frame(body,style='Card.TFrame',padding=8); leftshell.grid(row=0,column=0,sticky='ns',padx=(0,12)); leftshell.rowconfigure(0,weight=1); leftshell.columnconfigure(0,weight=1)
        tabs=ttk.Notebook(leftshell); tabs.grid(row=0,column=0,sticky='nsew'); self.tabs=tabs
        style.configure('TNotebook',background=PANEL,borderwidth=0); style.configure('TNotebook.Tab',padding=(10,8),font=(font[0],10,'bold'),background=BG,foreground=MUTED); style.map('TNotebook.Tab',background=[('selected',FIELD),('active','#39465a')],foreground=[('selected',INK)])
        left=ttk.Frame(tabs,style='Card.TFrame',padding=8,width=445); opts=ttk.Frame(tabs,style='Card.TFrame',padding=8,width=445); tabs.add(left,text='1 데이터'); tabs.add(opts,text='2 Figure'); comparison=ttk.Frame(tabs,style='Card.TFrame',padding=8,width=445); analysis_tab=ttk.Frame(tabs,style='Card.TFrame',padding=8,width=445); tabs.add(comparison,text='3 비교'); tabs.add(analysis_tab,text='4 분석'); self.analysis_tab=analysis_tab; self.comparison_tab=comparison
        right=ttk.Frame(body,style='Card.TFrame',padding=12); right.grid(row=0,column=1,sticky='nsew'); right.columnconfigure(0,weight=1); right.rowconfigure(1,weight=1)
        self.file_text=tk.StringVar(value='선택된 파일 없음'); self.sheet=tk.StringVar(); self.header=tk.StringVar(value='1'); self.x=tk.StringVar(); self.current=tk.StringVar(); self.mode=tk.StringVar(value='연속 데이터'); self.factor=tk.StringVar(value='1'); self.unit=tk.StringVar(value=RAW); self.drop=tk.StringVar(value='0'); self.deadband=tk.StringVar(value='0'); self.kind=tk.StringVar(value='Line'); self.xlabel=tk.StringVar(); self.ylabel=tk.StringVar(); self.limits=[tk.StringVar() for _ in range(4)]; self.sample=tk.StringVar(); self.multi=tk.BooleanVar(value=False); self.short_on=tk.BooleanVar(value=False); self.count_on=tk.BooleanVar(value=False); self.filter_on=tk.BooleanVar(value=False); self.cycle_text=tk.StringVar(value='1'); self.analysis_v=tk.StringVar(value='(없음)'); self.analysis_i=tk.StringVar(value='(없음)'); self.analysis_c=tk.StringVar(value='(자동 추정)'); self.volt_unit=tk.StringVar(value='V'); self.analysis_dead=tk.StringVar(value='0'); self.hard_mv=tk.StringVar(value='5'); self.drop_pct=tk.StringVar(value='40'); self.hard_drop=tk.StringVar(value='90'); self.window=tk.StringVar(value='6'); self.noise_mv=tk.StringVar(value='5'); self.noise_jumps=tk.StringVar(value='3'); self.before_soft=tk.BooleanVar(value=False); self.before_hard=tk.BooleanVar(value=False); self.key_status=tk.StringVar(value='키: 미등록'); self.session_key=None; self.metric_vars={k:tk.BooleanVar(value=False) for k in METRICS}; self.annotate_on=tk.BooleanVar(value=True); self.analysis_t=tk.StringVar(value='(없음)'); self.time_unit=tk.StringVar(value='미지정'); self.current_unit=tk.StringVar(value='미지정'); self.area=tk.StringVar(value=''); self.protocol=tk.StringVar(value=PROTOCOLS[0]); self.polarity=tk.StringVar(value='−I → +I'); self.ai_model=tk.StringVar(value=DEFAULT_MODEL); self.analysis_q=tk.StringVar(value='(없음)'); self.capacity_unit=tk.StringVar(value='미지정')
        box=ttk.LabelFrame(left,text='01  Excel 파일 / 시트',padding=5); box.pack(fill='x',pady=(0,6)); box.columnconfigure(1,weight=1)
        ttk.Button(box,text='엑셀 파일 열기 (.xlsx / .xlsm)',command=self.choose).grid(row=0,column=0,columnspan=2,sticky='ew'); ttk.Label(box,textvariable=self.file_text,style='Hint.TLabel',wraplength=330).grid(row=1,column=0,columnspan=2,sticky='w',pady=(4,4))
        self.sheetbox=self.combo(box,2,'시트',self.sheet); self.sheetbox.bind('<<ComboboxSelected>>',lambda e:self.load_columns())
        ttk.Label(box,text='헤더 행',style='Card.TLabel').grid(row=3,column=0,sticky='w'); row=ttk.Frame(box,style='Card.TFrame'); row.grid(row=3,column=1,sticky='ew'); ttk.Entry(row,textvariable=self.header,width=7).pack(side='left'); ttk.Button(row,text='열 읽기',command=self.load_columns).pack(side='left',padx=4); ttk.Label(box,text='0 = 헤더 없음',style='Hint.TLabel').grid(row=4,column=1,sticky='w')
        box=ttk.LabelFrame(left,text='02  X / Y 데이터 선택',padding=5); box.pack(fill='x',pady=(0,6)); box.columnconfigure(1,weight=1)
        ttk.Label(box,text='X 또는 Y 칸을 클릭해서 열을 지정하세요.',style='Hint.TLabel').grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,4))
        axesframe=ttk.Frame(box,style='Card.TFrame'); axesframe.grid(row=1,column=0,columnspan=2,sticky='ew'); axesframe.columnconfigure(0,weight=1)
        self.axes_table=ttk.Treeview(axesframe,columns=('col','header','x','y'),show='headings',height=7,selectmode='browse')
        for k,t,w in [('col','열',42),('header','데이터 이름',205),('x','X (1개)',65),('y','Y (복수)',75)]:
            self.axes_table.heading(k,text=t); self.axes_table.column(k,width=w,minwidth=35,stretch=(k=='header'),anchor='w' if k=='header' else 'center')
        self.axes_table.grid(row=0,column=0,sticky='ew'); scrollaxes=ttk.Scrollbar(axesframe,orient='vertical',command=self.axes_table.yview); scrollaxes.grid(row=0,column=1,sticky='ns'); self.axes_table.configure(yscrollcommand=scrollaxes.set)
        self.axes_table.bind('<Button-1>',self.axis_click)
        ab=ttk.Frame(box,style='Card.TFrame'); ab.grid(row=2,column=0,columnspan=2,sticky='ew',pady=3)
        ttk.Button(ab,text='선택 행 → X',command=lambda:self.axis_button('x')).pack(side='left',fill='x',expand=True,padx=(0,3)); ttk.Button(ab,text='선택 행 → Y 추가/해제',command=lambda:self.axis_button('y')).pack(side='left',fill='x',expand=True)
        self.axis_summary=tk.StringVar(value='X: 미선택 | Y: 미선택'); ttk.Label(box,textvariable=self.axis_summary,style='Hint.TLabel',wraplength=380).grid(row=3,column=0,columnspan=2,sticky='w',pady=(3,5))
        self.unitbox=self.combo(box,4,'X 단위 변환',self.unit,OPTIONS); self.unitbox.bind('<<ComboboxSelected>>',lambda e:self.apply_unit()); self.factorentry=self.entry(box,5,'X 배율',self.factor); self.unit_hint=tk.StringVar(value='원본 숫자를 그대로 사용합니다.'); ttk.Label(box,textvariable=self.unit_hint,style='Hint.TLabel',wraplength=350).grid(row=6,column=0,columnspan=2,sticky='w',pady=(4,0))
        box=ttk.LabelFrame(opts,text='03  곡선 연결 설정',padding=5); box.pack(fill='x',pady=(0,6)); box.columnconfigure(1,weight=1)
        self.modebox=self.combo(box,0,'구간 분리',self.mode,list(MODES)); self.modebox.bind('<<ComboboxSelected>>',lambda e:self.mode_state()); self.curbox=self.combo(box,1,'전류 열',self.current); self.dropentry=self.entry(box,2,'X 감소 기준',self.drop); self.deadentry=self.entry(box,3,'Rest 전류 기준',self.deadband); ttk.Label(box,text='임계값은 변환 전 원본 단위. 0 = 엄격 비교.',style='Hint.TLabel',wraplength=340).grid(row=4,column=0,columnspan=2,sticky='w')
        box=ttk.LabelFrame(opts,text='04  Figure 설정',padding=5); box.pack(fill='x',pady=(0,8)); box.columnconfigure(1,weight=1)
        self.combo(box,0,'Plot type',self.kind,list(origin_bridge.PLOT_IDS)); self.entry(box,1,'X 제목',self.xlabel); self.entry(box,2,'Y 제목',self.ylabel)
        for j,title in enumerate(('X 범위','Y 범위')):
            ttk.Label(box,text=title,style='Card.TLabel').grid(row=3+j,column=0,sticky='w'); r=ttk.Frame(box,style='Card.TFrame'); r.grid(row=3+j,column=1,sticky='ew'); ttk.Entry(r,textvariable=self.limits[2*j],width=12).pack(side='left'); ttk.Label(r,text=' ~ ',style='Card.TLabel').pack(side='left'); ttk.Entry(r,textvariable=self.limits[2*j+1],width=12).pack(side='left')
        ttk.Label(box,text='빈칸 = 자동 범위',style='Hint.TLabel').grid(row=5,column=1,sticky='w')
        styles=ttk.LabelFrame(opts,text='05  시료 스타일 / Legend',padding=5);styles.pack(fill='x',pady=(0,6))
        ttk.Checkbutton(styles,text='시료별 Origin 자동 Grouping',variable=self.group_on).pack(anchor='w')
        ttk.Checkbutton(styles,text='Legend 표시 (오른쪽 상단)',variable=self.legend_on,command=self.refresh_style).pack(anchor='w')
        ttk.Button(styles,text='현재 시료 이름 / 색상 / 선 굵기',command=lambda:self.edit_style(False)).pack(fill='x',pady=3)
        ttk.Label(styles,text='비교 목록의 개별 시료 편집은 3 비교 탭에서.',style='Hint.TLabel',wraplength=370).pack(anchor='w')
        ttk.Button(left,text='곡선 및 축 설정 →',command=lambda:tabs.select(opts)).pack(fill='x',pady=(5,0))
        ttk.Button(opts,text='← 데이터 선택',command=lambda:tabs.select(left)).pack(fill='x',pady=(5,0))
        self.build_comparison(comparison)
        self.build_analysis(analysis_tab); self.update_key_status()
        actions=ttk.Frame(leftshell,style='Card.TFrame'); actions.grid(row=1,column=0,columnspan=2,sticky='ew',pady=(8,0)); self.previewbtn=ttk.Button(actions,text='미리보기',command=self.preview); self.previewbtn.pack(side='left',fill='x',expand=True,padx=(0,5)); self.sendbtn=ttk.Button(actions,text='Origin으로 Plot',style='Primary.TButton',command=self.export); self.sendbtn.pack(side='left',fill='x',expand=True)
        top=ttk.Frame(right,style='Card.TFrame'); top.grid(row=0,column=0,sticky='ew'); ttk.Label(top,text='Figure Preview',style='Card.TLabel',font=(font[0],16,'bold')).pack(side='left'); ttk.Button(top,text='Preview PNG 저장',command=self.save_png).pack(side='right'); ttk.Button(top,text='로그',command=self.open_log).pack(side='right'); ttk.Button(top,text='예제 열기',command=self.open_demo).pack(side='right')
        graphframe=ttk.Frame(right,style='Card.TFrame'); graphframe.grid(row=1,column=0,sticky='nsew'); self.fig=Figure(figsize=(7,4.5),dpi=100,facecolor='white'); self.ax=self.fig.add_subplot(111); self.ax.set_xlabel('X'); self.ax.set_ylabel('Y'); self.fig.subplots_adjust(left=.13,bottom=.15,right=.96,top=.95); self.canvas=FigureCanvasTkAgg(self.fig,master=graphframe); self.canvas.get_tk_widget().pack(fill='both',expand=True); self.toolbar=PreviewToolbar(self.canvas,graphframe,pack_toolbar=False); self.toolbar.update(); self.toolbar.configure(background='#d8dce5'); self.toolbar.pack(side='bottom',fill='x'); tools=ttk.Frame(right,style='Card.TFrame'); tools.grid(row=2,column=0,sticky='ew',pady=(4,2)); self.nav_buttons={}; self.nav_text=tk.StringVar();
        for key,title in [('normal','일반'),('zoom','Zoom / 영역 확대'),('pan','화면 이동')]:
            b=ttk.Button(tools,text=title,style='Tool.TButton',command=lambda k=key:self.nav.set_mode(k)); b.pack(side='left',padx=(0,4)); self.nav_buttons[key]=b
        ttk.Button(tools,text='전체 보기',style='Tool.TButton',command=lambda:self.toolbar.home()).pack(side='left',padx=(0,5)); ttk.Label(tools,textvariable=self.nav_text,style='Hint.TLabel',wraplength=310).pack(side='left',fill='x',expand=True); self.nav=PreviewNavigation(self.canvas,self.toolbar,self.ax,self.nav_mode); self.toolbar.mode_changed=lambda: self.nav_mode(self.nav.current())
        self.summary=tk.StringVar(value='데이터를 선택한 후 미리보기를 눌러주세요.'); ttk.Label(right,textvariable=self.summary,style='Card.TLabel',font=(font[0],10,'bold'),wraplength=750).grid(row=3,column=0,sticky='w',pady=(5,5))
        lower=ttk.Notebook(right); lower.grid(row=4,column=0,sticky='ew'); self.lower=lower; tab=ttk.Frame(lower,style='Card.TFrame'); diag=ttk.Frame(lower,style='Card.TFrame'); lower.add(tab,text='측정 곡선'); lower.add(diag,text='셀 분석 결과'); self.diag_tab=diag
        self.table=ttk.Treeview(tab,columns=('curve','rows','n','end'),show='headings',height=5); self.table.pack(side='left',fill='both',expand=True); scroll=ttk.Scrollbar(tab,orient='vertical',command=self.table.yview); scroll.pack(side='right',fill='y'); self.table.configure(yscrollcommand=scroll.set)
        for k,t,w in [('curve','곡선',185),('rows','원본 Excel 행',105),('n','측정점',70),('end','X 마지막 값',95)]: self.table.heading(k,text=t); self.table.column(k,width=w,anchor='w' if k=='curve' else 'e')
        self.diag_text=tk.Text(diag,height=6,wrap='word',bg=FIELD,fg=INK,insertbackground=INK,relief='flat',font=(font[0],10),padx=8,pady=5); self.diag_text.pack(side='left',fill='both',expand=True); ds=ttk.Scrollbar(diag,orient='vertical',command=self.diag_text.yview);ds.pack(side='right',fill='y');self.diag_text.configure(yscrollcommand=ds.set,state='disabled'); self.diag_text.tag_configure('title',font=(font[0],11,'bold'),foreground='#d8e3ff',spacing1=8,spacing3=3); self.diag_text.tag_configure('bullet',lmargin1=5,lmargin2=20,spacing3=4); self.diag_text.tag_configure('note',foreground=MUTED,spacing3=4); self.write_diag('분석 옵션을 켜고 미리보기를 실행하세요.')
        self.mode_state(); self.apply_unit(); self.root.after(100,self.poll)
    def combo(self,box,r,label,var,values=()):
        ttk.Label(box,text=label,style='Card.TLabel').grid(row=r,column=0,sticky='w',pady=1,padx=(0,7)); w=ttk.Combobox(box,textvariable=var,values=values,state='readonly',width=28); w.grid(row=r,column=1,sticky='ew',pady=1); return w
    def entry(self,box,r,label,var):
        ttk.Label(box,text=label,style='Card.TLabel').grid(row=r,column=0,sticky='w',pady=1,padx=(0,7)); w=ttk.Entry(box,textvariable=var,width=28); w.grid(row=r,column=1,sticky='ew',pady=1); return w
    def open_demo(self):
        if self.busy:return
        p=BASE/'examples'/'demo_cells.xlsx'
        if not p.exists():
            from demo_data import make_demo
            p=Path.home()/'OriginPlotAssistant_demo'/'demo_cells.xlsx';p.parent.mkdir(parents=True,exist_ok=True);make_demo(p)
        self.multi.set(False);self.open_path(str(p));self.sheet.set('Data_B_chatter');self.load_columns();self.sample.set('Demo B (synthetic)');self.short_on.set(True);self.count_on.set(True);self.metric_vars['polar'].set(True);self.tabs.select(self.analysis_tab);self.preview()
    def choose(self):
        if self.busy:return
        p=filedialog.askopenfilename(filetypes=[('Excel workbook','*.xlsx *.xlsm')]);
        if p: self.open_path(p)
    def open_path(self,p):
        try:
            names=inspect(p); self.path=p; self.single_style=(COLORS[0],1.0); self.file_text.set(Path(p).name); self.sample.set(Path(p).stem[:55]); self.sheetbox['values']=names; self.sheet.set(next((n for n in names if n.lower().startswith('data')),names[0])); self.header.set('1'); self.load_columns()
        except Exception as e: self.error(e)
    def load_columns(self):
        if self.busy:return
        self.full_bundle=None; self.last_bundle=None; self.cycle_ids=(); self.cycle_vars={}; self.ai_summary=""; self.cycle_hint.set("새 시트 · Cycle 목록을 다시 읽으세요.") if hasattr(self,"cycle_hint") else None; self.draw_cycle_page(0)
        try:
            h=int(self.header.get()); assert h>=0,'헤더 행은 0 이상이어야 합니다.'
            self.labels,self.names,_=inspect(self.path,self.sheet.get(),h); self.curbox['values']=self.labels
            self.loaded_sheet=self.sheet.get(); self.loaded_header=h
            low=[v.lower().replace(' ','') for v in self.names]; x=next((i for i,v in enumerate(low) if 'q_s' in v or 'capacity' in v or '용량' in v),next((i for i,v in enumerate(self.names) if is_time(v) and suggest(v) in TIME_MODES and not any(t in v.lower() for t in ('step','cycle','구간'))),0)); y=next((i for i,v in enumerate(low) if ('voltage' in v or '전압' in v) and i!=x),next((i for i in range(len(low)) if i!=x),None)); cur=next((i for i,v in enumerate(low) if 'i_s' in v or 'current' in v or '전류' in v),None)
            self.xindex=x; self.yindices={y} if y is not None else set(); self.current.set(self.labels[cur] if cur is not None else ''); self.refresh_analysis_columns(cur)
            self.axes_table.delete(*self.axes_table.get_children())
            for i,name in enumerate(self.names): self.axes_table.insert('','end',iid=str(i),values=(get_column_letter(i+1),name or '(제목 없음)','',''))
            self.unit.set(suggest(self.names[x])); self.drop.set('0'); self.mode.set('전류 방향으로 분리 (Rest 제외)' if cur is not None and ('q_s' in low[x] or 'capacity' in low[x] or '용량' in low[x]) else '연속 데이터'); self.update_axes(); self.apply_unit(); self.mode_state(); self.result=None; self.preview_key=None; self.status.set('X/Y 선택을 확인한 뒤 미리보기 또는 Origin으로 Plot을 누르세요.')
        except Exception as e: self.labels=[]; self.error(e)
    def axis_click(self,event):
        if self.busy: return 'break'
        item=self.axes_table.identify_row(event.y); col=self.axes_table.identify_column(event.x)
        if item and col in ('#3','#4'):
            self.axes_table.selection_set(item); self.set_axis(int(item),'x' if col=='#3' else 'y'); return 'break'
    def axis_button(self,role):
        if self.busy: return
        items=self.axes_table.selection()
        if items: self.set_axis(int(items[0]),role)
        else: self.status.set('먼저 데이터 이름을 클릭하세요.')
    def set_axis(self,i,role):
        if role=='x':
            self.xindex=i; self.yindices.discard(i)
            self.unit.set(suggest(self.names[i])); self.apply_unit(); n=self.names[i].lower(); self.mode.set('연속 데이터' if is_time(n) else '전류 방향으로 분리 (Rest 제외)' if any(k in n for k in ('q_s','용량','capacity')) and self.current.get() in self.labels else '연속 데이터'); self.mode_state()
        elif i==self.xindex: self.status.set('X 열과 Y 열은 같을 수 없습니다.'); return
        elif i in self.yindices: self.yindices.remove(i)
        else: self.yindices.add(i)
        self.update_axes(); self.result=None; self.full_bundle=None; self.status.set('선택 변경됨. 미리보기 또는 Origin으로 Plot을 누르세요.')
    def update_axes(self):
        x=self.xindex; ys=sorted(self.yindices)
        for i,name in enumerate(self.names):
            self.axes_table.item(str(i),values=(get_column_letter(i+1),name or '(제목 없음)','● X' if i==x else '○','✓ Y' if i in ys else '□'))
        self.x.set(self.labels[x] if x is not None else '')
        self.axis_summary.set('X: '+(self.labels[x] if x is not None else '미선택')+'\nY: '+(', '.join(self.labels[j] for j in ys) if ys else '미선택'))
        n=self.names[ys[0]] if len(ys)==1 else 'Y'; self.ylabel.set(('Voltage (mV)' if 'mv' in n.lower() else 'Voltage (V)') if '전압' in n or 'voltage' in n.lower() else n)
    def apply_unit(self):
        mode=self.unit.get()
        if mode in FACTORS:
            self.factor.set(str(FACTORS[mode])); self.factorentry.configure(state='readonly')
        else: self.factorentry.configure(state='normal')
        if self.xindex is not None:
            self.xlabel.set(axis_label(self.names[self.xindex],mode) or get_column_letter(self.xindex+1))
        if mode in TIME_MODES:
            self.mode.set('연속 데이터'); self.mode_state()
            self.unit_hint.set('시간(h)으로 변환 · 축 제목: Test time (h) · 연속 모드')
        elif mode==CAPACITY: self.unit_hint.set('용량을 1000배 변환합니다. 원본은 변경하지 않습니다.')
        elif mode==CUSTOM: self.unit_hint.set('원하는 양수 배율을 직접 입력하세요.')
        else: self.unit_hint.set('원본 숫자를 그대로 사용합니다. 단위는 직접 확인하세요.')
        self.result=None; self.preview_key=None
    def nav_mode(self,key):
        for k,b in self.nav_buttons.items(): b.configure(style='Selected.Tool.TButton' if k==key else 'Tool.TButton')
        self.nav_text.set({'normal':'일반 · 휠 확대/축소', 'zoom':'Zoom · 왼쪽 드래그로 영역 확대', 'pan':'화면 이동 · 왼쪽 드래그'}[key]+'  |  우클릭: 모드 전환')
    def apply_icon(self):
        try:
            if sys.platform=='win32': self.root.iconbitmap(str(BASE/'app.ico'))
            self.icon=tk.PhotoImage(file=str(BASE/'app.png')); self.root.iconphoto(True,self.icon)
        except Exception: pass
    def build_comparison(self,box):
        ttk.Checkbutton(box,text='여러 데이터 한 Figure에 비교',variable=self.multi).pack(anchor='w',pady=(4,8))
        ttk.Label(box,text='1. 데이터 탭에서 파일·시트·X/Y 지정\n2. Figure/분석 탭에서 해당 시료의 열 설정\n3. 아래 이름을 지정하고 목록에 추가',style='Hint.TLabel',wraplength=390).pack(anchor='w',pady=4)
        ttk.Label(box,text='시료 이름 (범례)',style='Card.TLabel').pack(anchor='w'); ttk.Entry(box,textvariable=self.sample).pack(fill='x',pady=4)
        row=ttk.Frame(box,style='Card.TFrame');row.pack(fill='x',pady=4)
        ttk.Button(row,text='현재 설정 추가',style='Primary.TButton',command=self.add_source).pack(side='left',fill='x',expand=True,padx=(0,3));ttk.Button(row,text='선택 교체',command=lambda:self.add_source(True)).pack(side='left',fill='x',expand=True)
        fr=ttk.Frame(box,style='Card.TFrame');fr.pack(fill='both',expand=True,pady=5); self.source_table=ttk.Treeview(fr,columns=('sample','sheet','axes'),show='headings',height=9,selectmode='extended');self.source_table.pack(side='left',fill='both',expand=True);sb=ttk.Scrollbar(fr,orient='vertical',command=self.source_table.yview);sb.pack(side='right',fill='y');self.source_table.configure(yscrollcommand=sb.set)
        for k,t,w in [('sample','시료',140),('sheet','시트',100),('axes','X / Y',120)]:self.source_table.heading(k,text=t);self.source_table.column(k,width=w)
        ttk.Button(box,text='선택 시료 스타일 / 범례 이름 편집',command=lambda:self.edit_style(True)).pack(fill='x',pady=3); ttk.Button(box,text='선택 삭제',command=self.remove_source).pack(fill='x');ttk.Label(box,text='비교 모드 ON: 목록만 Plot. OFF: 현재 데이터만 Plot. 축 단위는 동일해야 합니다. Figure 탭의 현재 축 범위·제목·형식이 전체에 적용됩니다.',style='Hint.TLabel',wraplength=385).pack(anchor='w',pady=8)
    def check_style(self,style):
        # Explicit check mark instead of the clam theme's X indicator.
        self.check_images=[]
        for selected in (False,True):
            im=Image.new('RGBA',(20,20)); d=ImageDraw.Draw(im)
            d.rounded_rectangle((2,2,17,17),radius=3,fill=ACCENT if selected else FIELD,outline='#8c9cb6',width=1)
            if selected:d.line([(5,10),(8,13),(15,6)],fill='white',width=3,joint='curve')
            self.check_images.append(ImageTk.PhotoImage(im,master=self.root))
        style.element_create('OPA.Check.indicator','image',self.check_images[0],('selected',self.check_images[1]),width=22,sticky='w')
        style.layout('TCheckbutton',[('Checkbutton.padding',{'sticky':'nswe','children':[('OPA.Check.indicator',{'side':'left','sticky':''}),('Checkbutton.focus',{'side':'left','sticky':'w','children':[('Checkbutton.label',{'sticky':'nswe'})]})]})])
    def build_analysis(self,parent):
        # Scrollable analysis controls; cycle chooser is separately paginated.
        canvas=tk.Canvas(parent,bg=PANEL,highlightthickness=0,width=414); scroll=ttk.Scrollbar(parent,orient='vertical',command=canvas.yview); scroll.pack(side='right',fill='y');canvas.pack(side='left',fill='both',expand=True);canvas.configure(yscrollcommand=scroll.set)
        box=ttk.Frame(canvas,style='Card.TFrame',padding=(3,0)); win=canvas.create_window((0,0),window=box,anchor='nw'); box.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all'))); canvas.bind('<Configure>',lambda e:canvas.itemconfigure(win,width=e.width)); self.analysis_canvas=canvas
        group=ttk.LabelFrame(box,text='01  분석 옵션 · 필요한 항목만 선택',padding=6);group.pack(fill='x',pady=(0,5));group.columnconfigure(0,weight=1);group.columnconfigure(1,weight=1)
        checks=[('Hard / Soft short 의심',self.short_on),('Cycle 수 / 구동 횟수',self.count_on),*[(v,self.metric_vars[k]) for k,v in METRICS.items()]]
        for i,(label,var) in enumerate(checks):ttk.Checkbutton(group,text=label,variable=var,command=self.short_changed if var is self.short_on else self.analysis_changed).grid(row=i//2,column=i%2,sticky='w',pady=2)
        ttk.Checkbutton(group,text='Figure Preview에 분석 마커 / 요약 표시',variable=self.annotate_on,command=self.annotation_changed).grid(row=(len(checks)+1)//2,column=0,columnspan=2,sticky='w',pady=3)
        ttk.Button(group,text='AI 진단 (Gemini API)',command=self.run_ai).grid(row=(len(checks)+1)//2+1,column=0,columnspan=2,sticky='ew',pady=3)
        group=ttk.LabelFrame(box,text='02  Cycle 선택',padding=6);group.pack(fill='x',pady=5)
        ttk.Checkbutton(group,text='선택 Cycle만 표시 / Origin 전송',variable=self.filter_on,command=self.filter_changed).pack(anchor='w')
        ttk.Checkbutton(group,text='최초 Soft short 의심 전 Cycle만',variable=self.before_soft,command=lambda:self.short_filter_changed('Soft')).pack(anchor='w')
        ttk.Checkbutton(group,text='최초 Hard short 의심 전 Cycle만',variable=self.before_hard,command=lambda:self.short_filter_changed('Hard')).pack(anchor='w')
        ttk.Label(group,text='의심 발생 Cycle 전체 제외 · 미검출 시 전체 유지',style='Hint.TLabel',wraplength=365).pack(anchor='w')
        r=ttk.Frame(group,style='Card.TFrame');r.pack(fill='x',pady=3)
        ttk.Button(r,text='Cycle 체크 목록 열기',command=self.open_cycle_picker).pack(side='left',fill='x',expand=True);ttk.Button(r,text='전체 선택',command=lambda:self.select_all_cycles(True)).pack(side='left',padx=3)
        self.cycle_hint=tk.StringVar(value='데이터 분석 후 Cycle 목록이 표시됩니다.');ttk.Label(group,textvariable=self.cycle_hint,style='Hint.TLabel',wraplength=365).pack(anchor='w')
        group=ttk.LabelFrame(box,text='03  시험 유형 / 현재 시료 분석 열',padding=5);group.pack(fill='x',pady=5);group.columnconfigure(1,weight=1)
        self.combo(group,0,'시험 유형',self.protocol,PROTOCOLS);self.avbox=self.combo(group,1,'전압 열',self.analysis_v);self.aibox=self.combo(group,2,'전류 열',self.analysis_i);self.acbox=self.combo(group,3,'Cycle 열',self.analysis_c);self.atbox=self.combo(group,4,'시험 시간 열',self.analysis_t);self.combo(group,5,'전압 단위',self.volt_unit,('V','mV'));self.combo(group,6,'시간 단위',self.time_unit,TIME_UNITS);self.combo(group,7,'전류 단위',self.current_unit,CURRENT_UNITS);self.entry(group,8,'전극 면적 (cm²)',self.area);self.combo(group,9,'CE 계산 방향',self.polarity,('−I → +I','+I → −I'));self.entry(group,10,'Rest 전류 기준',self.analysis_dead);self.aqbox=self.combo(group,11,'Capacity 열 (구간별)',self.analysis_q);self.combo(group,12,'용량 단위',self.capacity_unit,CAPACITY_UNITS)
        ttk.Label(group,text='시험 유형·면적은 전체 비교 시료 공통. 다른 경우 각각 분석 권장. 시간/전류 단위는 실제 원본 확인. 비교 목록 추가 시 열·단위 저장.',style='Hint.TLabel',wraplength=370).grid(row=13,column=0,columnspan=2,sticky='w',pady=4)
        group=ttk.LabelFrame(box,text='04  Short 탐색 기준 · 수정 가능',padding=5);group.pack(fill='x',pady=5);group.columnconfigure(1,weight=1)
        self.entry(group,0,'Hard |V| 이하 (mV)',self.hard_mv);self.entry(group,1,'Hard 감소율 (%)',self.hard_drop);self.entry(group,2,'Soft 감소율 (%)',self.drop_pct);self.entry(group,3,'지속 기준 (측정점)',self.window);self.entry(group,4,'노이즈 급변 (mV)',self.noise_mv);self.entry(group,5,'반복 급변 횟수',self.noise_jumps)
        ttk.Button(group,text='기본값 복원',command=self.restore_thresholds).grid(row=6,column=0,columnspan=2,sticky='ew',pady=3)
        ttk.Label(group,text='Li metal / 무음극 시험 전용. 동일 전류 ±5%, 전환 직후 제외. 전압 급락·반복 노이즈·지속 저전압 탐색. 확정 판정 아님.',style='Hint.TLabel',wraplength=370).grid(row=7,column=0,columnspan=2,sticky='w')
        group=ttk.LabelFrame(box,text='05  AI 진단 · 선택 / 온라인',padding=5);group.pack(fill='x',pady=5);group.columnconfigure(1,weight=1)
        self.entry(group,0,'Gemini 모델',self.ai_model);ttk.Button(group,text='AI 진단 (Gemini API)',command=self.run_ai).grid(row=1,column=0,columnspan=2,sticky='ew',pady=4);ttk.Button(group,text='진단용 요약 복사',command=self.copy_ai).grid(row=2,column=0,columnspan=2,sticky='ew')
        ttk.Label(group,textvariable=self.key_status,style='Hint.TLabel').grid(row=3,column=0,columnspan=2,sticky='w',pady=3)
        ttk.Button(group,text='키 등록 / 변경',command=self.register_key).grid(row=4,column=0,sticky='ew',padx=(0,3)); ttk.Button(group,text='저장 키 삭제',command=self.forget_key).grid(row=4,column=1,sticky='ew')
        ttk.Label(group,text='Gemini 무료 한도 또는 유료 프로젝트. 키는 Windows 사용자 암호화 저장. 수치 요약만 매번 승인 후 전송 (무료 API는 제품 개선에 사용될 수 있음).',style='Hint.TLabel',wraplength=370).grid(row=5,column=0,columnspan=2,sticky='w',pady=4)
        ttk.Button(box,text='분석 설정 적용 / 미리보기',style='Primary.TButton',command=self.preview).pack(fill='x',pady=5)
        # Mouse wheel scroll only on analysis controls (not on figure).
        def wheel(e):canvas.yview_scroll(-1 if e.delta>0 else 1,'units');return 'break'
        def bind_all_children(w):
            if not isinstance(w,(ttk.Combobox,ttk.Entry)):w.bind('<MouseWheel>',wheel,add='+')
            for c in w.winfo_children():bind_all_children(c)
        bind_all_children(box)
    def restore_thresholds(self):
        for v,x in ((self.hard_mv,'5'),(self.hard_drop,'90'),(self.drop_pct,'40'),(self.window,'6'),(self.noise_mv,'5'),(self.noise_jumps,'3')):v.set(x)
    def short_filter_changed(self,kind):
        if kind=='Soft' and self.before_soft.get():self.before_hard.set(False)
        if kind=='Hard' and self.before_hard.get():self.before_soft.set(False)
        if self.before_soft.get() or self.before_hard.get():
            self.short_on.set(True);self.annotate_on.set(True)
        self.analysis_changed()
    def short_changed(self):
        if self.short_on.get():self.annotate_on.set(True)
        elif self.before_soft.get() or self.before_hard.get():
            self.before_soft.set(False);self.before_hard.set(False)
        self.analysis_changed()
    def analysis_changed(self):
        if not self.path:return
        if self.analysis_pending:self.root.after_cancel(self.analysis_pending)
        self.analysis_pending=self.root.after(220,self.apply_changed_options)
    def apply_changed_options(self):
        self.analysis_pending=None
        if self.busy:self.analysis_dirty=True
        else:self.analysis_dirty=False;self.preview()
    def annotation_changed(self):
        if self.full_bundle and not self.busy:self.refresh_cached_view()
    def filter_changed(self):
        if not self.path:return
        if self.filter_on.get():self.open_cycles_after=True
        if self.full_bundle and all(b[2] is not None for b in self.full_bundle) and not self.busy:
            self.refresh_cached_view()
            if self.open_cycles_after and self.cycle_ids:self.open_cycles_after=False;self.open_cycle_picker()
        else:self.analysis_changed()
    def open_cycle_picker(self):
        if not self.cycle_ids:
            self.filter_on.set(True);self.open_cycles_after=True
            self.analysis_changed();self.status.set('Cycle 목록 읽는 중…');return
        if getattr(self,'cycle_dialog',None) is not None and self.cycle_dialog.winfo_exists():self.cycle_dialog.lift();return
        w=tk.Toplevel(self.root);self.cycle_dialog=w;w.title('Cycle 선택');w.configure(bg=BG);w.geometry('430x510');w.transient(self.root)
        ttk.Label(w,text='Cycle 선택 · 클릭 즉시 미리보기',font=('Malgun Gothic' if sys.platform=='win32' else 'NanumGothic',12,'bold')).pack(anchor='w',padx=12,pady=9)
        r=ttk.Frame(w);r.pack(fill='x',padx=10);ttk.Button(r,text='전체 체크',command=lambda:self.select_all_cycles(True)).pack(side='left',expand=True,fill='x');ttk.Button(r,text='전체 해제',command=lambda:self.select_all_cycles(False)).pack(side='left',expand=True,fill='x',padx=5)
        self.cycle_page=0;self.cycle_grid=ttk.Frame(w,style='Card.TFrame',padding=6);self.cycle_grid.pack(fill='both',expand=True,padx=10,pady=8)
        r=ttk.Frame(w);r.pack(fill='x',padx=10,pady=5);ttk.Button(r,text='이전',command=lambda:self.draw_cycle_page(-1)).pack(side='left');self.page_label=ttk.Label(r,text='');self.page_label.pack(side='left',expand=True);ttk.Button(r,text='다음',command=lambda:self.draw_cycle_page(1)).pack(side='right');ttk.Button(w,text='닫기',command=w.destroy).pack(fill='x',padx=10,pady=(0,10));self.draw_cycle_page(0)
    def draw_cycle_page(self,delta):
        if not getattr(self,'cycle_grid',None) or not self.cycle_grid.winfo_exists():return
        pages=max(1,(len(self.cycle_ids)+39)//40);self.cycle_page=max(0,min(pages-1,self.cycle_page+delta));self.page_label.configure(text=f'{self.cycle_page+1} / {pages}')
        for child in self.cycle_grid.winfo_children():child.destroy()
        for i,k in enumerate(self.cycle_ids[self.cycle_page*40:(self.cycle_page+1)*40]):
            ttk.Checkbutton(self.cycle_grid,text=f'Cycle {k}',variable=self.cycle_vars[k],command=self.cycle_changed).grid(row=i//3,column=i%3,sticky='w',padx=7,pady=2)
    def select_all_cycles(self,value):
        for v in self.cycle_vars.values():v.set(value)
        if self.cycle_vars:self.cycle_changed()
    def cycle_changed(self):
        self.filter_on.set(True)
        if self.pending_cycle:self.root.after_cancel(self.pending_cycle)
        self.pending_cycle=self.root.after(180,self.refresh_cached_view)
    def view_bundle(self,bundle,filtered,selected):
        out=[];self.cutoff_notes={}
        cutoff='Soft' if self.before_soft.get() else 'Hard' if self.before_hard.get() else None
        for name,res,a,curves,ss,mapping in bundle:
            allowed=set(selected) if filtered and selected is not None else None
            if cutoff:
                if a is None or not a.short_enabled or mapping[0] is None or mapping[1] is None or '판정 보류' in a.note:
                    self.cutoff_notes[(name,ss[0])]='Short 분석 불가 → 전체 기록 유지 (필터 미적용)'
                else:
                    before,note=before_short_cycles(a,cutoff);self.cutoff_notes[(name,ss[0])]=note
                    if before is not None:allowed=before if allowed is None else allowed&before
            subset=filter_curves(curves,a,allowed) if allowed is not None and a and a.cycles else ([] if allowed is not None else curves)
            out.append((name,res,a,subset,ss,mapping))
        return out
    def refresh_cached_view(self):
        self.pending_cycle=None
        if self.busy or not self.full_bundle:return
        try:
            settings=self.last_settings;short,count,_,_=self.last_flags;filtered=self.filter_on.get();selected={k for k,v in self.cycle_vars.items() if v.get()} if filtered else None
            self.render(self.view_bundle(self.full_bundle,filtered,selected),settings,(short,count,filtered,selected))
        except Exception as e:self.error(e)
    def update_cycle_ids(self,bundle):
        ids=tuple(sorted({k for b in bundle if b[2] is not None for k in b[2].cycles})); old=self.cycle_vars
        if ids!=self.cycle_ids:
            self.cycle_ids=ids; self.cycle_vars={k:tk.BooleanVar(value=old[k].get() if k in old else False) for k in ids};self.draw_cycle_page(0)
        self.cycle_hint.set(f'{sum(v.get() for v in self.cycle_vars.values())}/{len(ids)}개 Cycle 체크 · 미선택은 숨김')
    def refresh_analysis_columns(self,cur):
        vs=['(없음)',*self.labels];self.avbox['values']=vs;self.aibox['values']=vs;self.acbox['values']=['(자동 추정)',*self.labels]
        volt=next((i for i,n in enumerate(self.names) if 'voltage' in n.lower() or '전압' in n),None);cyc=next((i for i,n in enumerate(self.names) if 'cycle' in n.lower() or '사이클' in n),None)
        self.analysis_v.set(self.labels[volt] if volt is not None else '(없음)');self.analysis_i.set(self.labels[cur] if cur is not None else '(없음)');self.analysis_c.set(self.labels[cyc] if cyc is not None else '(자동 추정)');self.volt_unit.set('mV' if volt is not None and 'mv' in self.names[volt].lower() else 'V')
        self.atbox['values']=vs; ti=next((i for i,n in enumerate(self.names) if is_time(n)),None); self.analysis_t.set(self.labels[ti] if ti is not None else '(없음)'); self.time_unit.set({'초 (s) → 시간 (h)':'s','분 (min) → 시간 (h)':'min','밀리초 (ms) → 시간 (h)':'ms','시간 (h) 유지':'h'}.get(suggest(self.names[ti]),'미지정') if ti is not None else '미지정'); n=self.names[cur].lower().replace(' ','').replace('cm2','cm²').replace('cm^2','cm²') if cur is not None else ''; self.current_unit.set(next((u for u in ('mA/cm²','A/cm²','mA/g','A/g','µA','mA','A') if '('+u.lower()+')' in n or '['+u.lower()+']' in n),'미지정'))
        self.aqbox['values']=vs; qi=next((i for i,n in enumerate(self.names) if any(k in n.lower() for k in ('q_s','capacity','용량'))),None);self.analysis_q.set(self.labels[qi] if qi is not None else '(없음)');qn=self.names[qi].lower().replace(' ','').replace('cm2','cm²').replace('cm^2','cm²') if qi is not None else '';self.capacity_unit.set(next((u for u in CAPACITY_UNITS[1:] if '('+u.lower()+')' in qn or '['+u.lower()+']' in qn),'미지정'))
    def analysis_mapping(self):
        def idx(v):return self.labels.index(v.get()) if v.get() in self.labels else None
        return (idx(self.analysis_v),idx(self.analysis_i),idx(self.analysis_c),float(self.analysis_dead.get()),0.001 if self.volt_unit.get()=='mV' else 1.,idx(self.analysis_t),self.time_unit.get(),self.current_unit.get(),idx(self.analysis_q),self.capacity_unit.get())
    def add_source(self,replace=False):
        if self.busy:return
        try:
            settings=self.settings();name=self.sample.get().strip() or Path(self.path).stem; a=settings[0]; mapping=self.analysis_mapping(); axes=f'{get_column_letter(a[2]+1)} / '+','.join(get_column_letter(j+1) for j in a[3]); item=(name,settings,mapping,axes)
            if replace:
                sel=self.source_table.selection()
                if len(sel)!=1:raise ValueError('교체할 목록의 시료 한 개를 선택하세요.')
                self.sources[int(sel[0])]=item
            else:self.sources.append(item);self.source_styles.append((COLORS[len(self.source_styles)%len(COLORS)],1.0))
            self.multi.set(True);self.full_bundle=None;self.refresh_sources();self.status.set(f'{name} · 비교 목록 {len(self.sources)}개')
        except Exception as e:self.error(e)
    def remove_source(self):
        if self.busy:return
        for i in sorted(map(int,self.source_table.selection()),reverse=True):del self.sources[i];del self.source_styles[i]
        self.full_bundle=None;self.refresh_sources()
    def refresh_sources(self):
        self.source_table.delete(*self.source_table.get_children())
        for i,(name,settings,mapping,axes) in enumerate(self.sources):self.source_table.insert('','end',iid=str(i),values=(name,settings[0][1],axes))
    def refresh_style(self):
        # Re-render cached numerical data; no Excel read. A new preview is needed after source edits.
        if self.busy:return
        if self.full_bundle and self.last_settings:self.refresh_cached_view()
    def edit_style(self,comparison):
        if self.busy:return
        if comparison:
            sel=self.source_table.selection()
            if len(sel)!=1:return self.error('편집할 시료 하나를 선택하세요.')
            idx=int(sel[0]);name=self.sources[idx][0];color,width=self.source_styles[idx]
        else:
            if not self.path:return self.error('먼저 Excel 파일을 선택하세요.')
            idx=None;name=self.sample.get();color,width=self.single_style
        w=tk.Toplevel(self.root);w.title('시료 스타일 / Legend');w.configure(bg=PANEL);w.transient(self.root);w.grab_set()
        f=ttk.Frame(w,style='Card.TFrame',padding=16);f.pack(fill='both',expand=True);f.columnconfigure(1,weight=1)
        nv=tk.StringVar(value=name);cv=tk.StringVar(value=color);wv=tk.StringVar(value=str(width))
        self.entry(f,0,'범례 / 시료 이름',nv);self.entry(f,1,'선 색상 (HEX)',cv);self.entry(f,2,'선 굵기 (pt)',wv)
        def pick():
            c=colorchooser.askcolor(color=cv.get(),parent=w)[1]
            if c:cv.set(c)
        ttk.Button(f,text='색상 선택',command=pick).grid(row=3,column=0,columnspan=2,sticky='ew',pady=4)
        def save():
            import re
            try:
                n=nv.get().strip();co=cv.get().strip();wd=float(wv.get())
                if not n or len(n)>100 or any(x in n for x in '\r\n'):raise ValueError('시료명은 1~100자, 한 줄로 입력하세요.')
                if not re.fullmatch(r'#[0-9a-fA-F]{6}',co) or not .2<=wd<=6:raise ValueError('HEX 색상 (#RRGGBB), 굵기 0.2~6 pt를 입력하세요.')
                if idx is None:self.sample.set(n);self.single_style=(co,wd)
                else:
                    old=self.sources[idx];self.sources[idx]=(n,*old[1:]);self.source_styles[idx]=(co,wd);self.refresh_sources();self.source_table.selection_set(str(idx))
                w.destroy();self.full_bundle=None;self.preview()
            except Exception as e:messagebox.showerror('스타일 설정',str(e),parent=w)
        ttk.Button(f,text='적용 및 미리보기',style='Primary.TButton',command=save).grid(row=4,column=0,columnspan=2,sticky='ew',pady=4)
        ttk.Button(f,text='취소',command=w.destroy).grid(row=5,column=0,columnspan=2,sticky='ew')
    def write_diag(self,text):
        self.diag_text.configure(state='normal');self.diag_text.delete('1.0','end');
        if isinstance(text,list):
            for title,lines in text:
                self.diag_text.insert('end',title+'\n','title')
                for line in lines:self.diag_text.insert('end','– '+line+'\n','bullet')
                self.diag_text.insert('end','\n')
        else:self.diag_text.insert('1.0',text)
        self.diag_text.configure(state='disabled')
    def mode_state(self):
        m=MODES[self.mode.get()]; self.curbox.configure(state='readonly' if m=='current' else 'disabled'); self.deadentry.configure(state='normal' if m=='current' else 'disabled'); self.dropentry.configure(state='normal' if m!='continuous' else 'disabled')
    def settings(self):
        if not self.path or self.x.get() not in self.labels: raise ValueError('엑셀과 X/Y 열을 선택하세요.')
        ycols=tuple(sorted(self.yindices)); xcol=self.xindex; cur=self.labels.index(self.current.get()) if self.current.get() in self.labels else None; h=int(self.header.get());
        if h<0: raise ValueError('헤더 행은 0 이상이어야 합니다.')
        if self.sheet.get()!=self.loaded_sheet or h!=self.loaded_header: raise ValueError('시트/헤더가 변경되었습니다. 열 읽기를 다시 누르세요.')
        if not ycols: raise ValueError('Y 열을 1개 이상 선택하세요.')
        factor=float(self.factor.get()); mode=MODES[self.mode.get()]; drop=float(self.drop.get()) if mode!='continuous' else 0.; dead=float(self.deadband.get()) if mode=='current' else 0.
        limits=tuple(float(v.get()) if v.get().strip() else None for v in self.limits)
        if any(v is not None and not math.isfinite(v) for v in limits) or any(a is not None and b is not None and a>=b for a,b in (limits[:2],limits[2:])): raise ValueError('축 범위를 확인하세요.')
        args=(self.path,self.sheet.get(),xcol,ycols,h,mode,cur,factor,drop,dead)
        xl=self.xlabel.get(); yl=self.ylabel.get()
        if self.unit.get() in TIME_MODES: xl='Test time (h)'
        elif factor!=1 and (xl==self.names[xcol] or xl=='Specific capacity (Ah/g)'): xl=xl.replace('Ah/g','mAh/g') if factor==1000 and 'Ah/g' in xl and 'mAh/g' not in xl else f'{xl} × {factor:g}'
        return args,xl,yl,self.kind.get(),limits
    def error(self,e):
        self.status.set(str(e)); messagebox.showerror('오류',str(e))
    def set_busy(self,b):
        self.busy=b; self.previewbtn.configure(state='disabled' if b else 'normal'); self.sendbtn.configure(state='disabled' if b else 'normal')
        if not b and self.analysis_dirty:self.analysis_dirty=False;self.analysis_pending=self.root.after(220,self.apply_changed_options)
    def prepare(self,export=False):
        if self.busy:return
        try:
            settings=self.settings();short,count,filtered=self.short_on.get(),self.count_on.get(),self.filter_on.get();enabled=tuple(k for k,v in self.metric_vars.items() if v.get());protocol=self.protocol.get();polarity=self.polarity.get();area=float(self.area.get() or 0)
            if not math.isfinite(area) or area<0:raise ValueError('전극 면적을 확인하세요.')
            if self.multi.get():
                if not self.sources:raise ValueError('비교 목록에 시료를 추가하세요.')
                sources=list(self.sources);labels={(item[1][1],item[1][2]) for item in sources}
                if len(labels)>1 and export and not messagebox.askyesno('축 확인','저장된 X/Y축 제목이 서로 다릅니다. 단위가 같은지 확인하세요. 그래도 비교할까요?'):return
            else:sources=[(self.sample.get().strip() or Path(self.path).stem,settings,self.analysis_mapping(),'')]
            thresholds=(float(self.hard_mv.get()),float(self.drop_pct.get()),int(self.window.get()),float(self.hard_drop.get()),float(self.noise_mv.get()),int(self.noise_jumps.get()))
            cutoff=self.before_soft.get() or self.before_hard.get(); need=short or count or filtered or cutoff or bool(enabled); do_short=(short or cutoff or 'ccd' in enabled) and protocol in METAL_PROTOCOLS
            selected={k for k,v in self.cycle_vars.items() if v.get()} if self.cycle_ids else None
        except Exception as e:self.error(e);return
        self.bundle_styles=list(self.source_styles) if self.multi.get() else [self.single_style]
        self.set_busy(True);self.status.set('Excel 데이터 / 분석 읽는 중…')
        def job():
            try:
                bundle=[]
                for name,ss,mapping,axes in sources:
                    args=ss[0];stamp=os.stat(args[0]).st_mtime_ns;res=cached_curves(stamp,args);a=None
                    if need:
                        a=cached_analysis(stamp,args[0],args[1],args[4],mapping,thresholds,do_short,protocol,polarity,area,enabled)
                    bundle.append((name,res,a,res.curves,ss,mapping))
                self.events.put(('preview',bundle,settings,export,(short or cutoff,count,filtered,selected)))
            except Exception as e:self.events.put(('error',str(e)))
        threading.Thread(target=job,daemon=True).start()
    def preview(self): self.prepare(False)
    def export(self): self.prepare(True)
    def render(self,bundle,settings,flags):
        args,xl,yl,kind,limits=settings;short,count,filtered,selected=flags;self.last_bundle=bundle;self.preview_key=args;self.render_revision+=1;self.ax.clear();allcurves=[];blocks=[];colors=COLORS;markers=[];overlay=[];annotate=self.annotate_on.get();total=sum(len(b[3]) for b in bundle); budget=max(100,min(12000,180000//max(1,total)))
        for i,(name,res,a,curves,ss,mapping) in enumerate(bundle):
            color,width=(self.bundle_styles[i] if i<len(self.bundle_styles) else self.single_style);labeled=False
            for j,c in enumerate(curves):
                label=name if not labeled else '_nolegend_';labeled=True;co=color;kw={'color':co,'label':label};px,py=preview_xy(c,budget)
                if kind=='Scatter' or len(c.x)==1:self.ax.scatter(px,py,s=5,**kw)
                else:self.ax.plot(px,py,lw=width,marker='.' if kind=='Line + Symbol' else None,ms=2,**kw)
                allcurves.append(Curve(f'{name} · {c.name}' if len(bundle)>1 else c.name,c.x,c.y,c.first_row,c.last_row,c.ycol,co,i,name,width))
            if a is None:continue
            lines=[]; ids=list(a.cycles); cut_note=getattr(self,'cutoff_notes',{}).get((name,ss[0]));
            if cut_note:lines.append(cut_note);overlay.append((name,cut_note))
            if count:
                line=f'Cycle {len(ids)}개 기록 / Plating/Stripping 양쪽 관찰 '+(f'{len(a.paired)}개' if mapping[1] is not None else '미확인');lines.append(line+' (완료 미확정)');overlay.append((name,line))
                h=next((e for e in a.events if e.kind.startswith('Hard')),None)
                if h:lines.append(f'Hard 의심 전 Plating/Stripping 양쪽 관찰 {sum(a.cycles[k][1]<h.row for k in a.paired)}개')
            if filtered:lines.append(f'선택 Cycle {len(set(a.cycles)&selected)}개 요청 / 전체 {len(ids)}개 · 분석 수치는 전체 기록 기준')
            def marker(row,label,co,shape,only_voltage=True):
                for c in curves:
                    if (not only_voltage or c.ycol==mapping[0]) and c.first_row<=row<=c.last_row and len(c.x)==c.last_row-c.first_row+1:
                        k=row-c.first_row;markers.append((c.x[k],c.y[k],label,co,shape));return True
                return False
            if short:
                if not a.short_enabled:lines.append('Short 판정 보류: Li metal 시험 유형을 선택하세요.')
                elif mapping[0] is None or mapping[1] is None or '판정 보류' in a.note:lines.append('Short 판정 보류: 유효 전압 및 부호 있는 전류 필요')
                else:
                    hn=sum(e.kind.startswith('Hard') for e in a.events);sn=len(a.events)-hn;lines.append(f'Short 의심: Hard {hn} / Soft {sn} (미검출 ≠ 무단락)');overlay.append((name,f'Hard? {hn} · Soft? {sn}'))
                    shown=0; first=set()
                    for e in a.events:
                        h=e.kind.startswith('Hard');kindtag='Hard' if h else 'Soft';label=kindtag+' short?'+f' C{e.cycle if e.cycle>=0 else "?"}'
                        if kindtag in first:label=kindtag+'?'
                        first.add(kindtag)
                        shown+=bool(marker(e.row,label,'#c63e36' if h else '#c48116','X' if h else '^'))
                    if a.events and not shown:lines.append('이상 위치가 현재 그림에 없음: Voltage Y열·Cycle 필터 확인.')
                    elif shown and not annotate:lines.append('Figure 마커 표시 옵션 OFF.')
                    for typ in ('Soft','Hard'):
                        e=next((z for z in a.events if z.kind.startswith(typ)),None)
                        if e:lines.append(f'최초 {typ} short 의심 전 Cycle: '+str(sum(end<a.cycles[e.cycle][0] for _,end in a.cycles.values())) if e.cycle in a.cycles else f'최초 {typ} short: Cycle 번호 미확인')
                    for e in a.events[:3]:lines.append(f'{e.kind} · C{e.cycle} / 행 {e.row:,}: {e.reason}')
                    if len(a.events)>3:lines.append(f'외 {len(a.events)-3}개 · 그래프 마커 참고')
            for m in a.metrics:
                lines.append(METRICS[m.key]+': '+m.text); overlay.append((name,METRICS[m.key]+': '+m.text.split(' · ')[0]))
                for row,label in m.markers:marker(row,label,'#4266b3','o',m.key not in ('time','charge','retention'))
            if lines:blocks.append(((name+'  |  ' if name!=Path(ss[0][0]).stem else '')+Path(ss[0][0]).name+' / '+ss[0][1],lines))
        self.ax.set_xlabel(xl);self.ax.set_ylabel(yl);self.ax.spines[['top','right']].set_visible(False);self.ax.tick_params(direction='out');self.ax.set_xlim(left=limits[0],right=limits[1]);self.ax.set_ylim(bottom=limits[2],top=limits[3]);
        if annotate:
            for x,y,label,co,shape in markers:self.ax.scatter([x],[y],s=65 if shape in ('X','^') else 38,marker=shape,color=co,edgecolor='white',linewidth=.6,zorder=7)
            xmin,xmax=self.ax.get_xlim();ymin,ymax=self.ax.get_ylim(); labelled=sorted(markers,key=lambda m:0 if 'short?' in m[2] else 1 if m[4] in ('X','^') else 2)
            placed=[]
            for idx,(x,y,label,co,shape) in enumerate(labelled[:30]):
                # Prioritize short labels; suppress nearby ordinary labels to keep them legible.
                if shape not in ('X','^') and any(abs(x-a)<.055*max(xmax-xmin,1e-12) and abs(y-b)<.09*max(ymax-ymin,1e-12) for a,b in placed):continue
                placed.append((x,y))
                dx=-6 if x>xmin+.82*(xmax-xmin) else 6;dy=-12-9*(idx%2) if y>ymin+.85*(ymax-ymin) else 8+9*(idx%2);self.ax.annotate(label,(x,y),xytext=(dx,dy),ha='right' if dx<0 else 'left',textcoords='offset points',fontsize=9 if shape in ('X','^') else 8,color=co,annotation_clip=True, fontweight='bold' if 'short?' in label else 'normal',arrowprops=dict(arrowstyle='-',color=co,lw=.7) if 'short?' in label else None)
            off=sum(1 for x,y,label,co,shape in markers if shape in ('X','^') and not (min(xmin,xmax)<=x<=max(xmin,xmax) and min(ymin,ymax)<=y<=max(ymin,ymax)))
            if off:overlay.insert(0,('',f'Short markers outside axis: {off}'))
            if overlay:
                text='\n'.join((f'{name}: ' if len(bundle)>1 and name else '')+line[:100] for name,line in overlay[:5]);text+=f'\n+ {len(overlay)-5} 항목 (셀 분석 결과)' if len(overlay)>5 else '';self.ax.text(.015,.985,text,transform=self.ax.transAxes,ha='left',va='top',fontsize=8,color='#26354b',bbox=dict(boxstyle='round,pad=.5',facecolor='white',edgecolor='#a4b2c8',alpha=.85),zorder=9)
        if allcurves and self.legend_on.get():self.ax.legend(frameon=True,fontsize=9,loc='upper right',framealpha=.9)
        self.result=Result(allcurves,sum(len(c.x) for c in allcurves),sum(b[1].excluded for b in bundle));self.nav.reset();self.canvas.draw_idle();self.summary.set(f'시료 {len(bundle)}개 | 곡선 {len(allcurves)}개 | 원본 {self.result.included:,}점 | 화면 경량화 · 전송 원본 유지'+(' | Cycle 필터 ON' if filtered else '')+(' | Short 이전 Cycle 필터 ON' if self.before_soft.get() or self.before_hard.get() else ''))
        self.table.delete(*self.table.get_children());
        for c in allcurves[:1000]:self.table.insert('','end',values=(c.name,f'{c.first_row}–{c.last_row}',f'{len(c.x):,}',f'{c.x[-1]:.7g}'))
        self.cycle_hint.set(f'{sum(v.get() for v in self.cycle_vars.values())}/{len(self.cycle_ids)}개 Cycle 체크 · 미선택은 숨김' if self.filter_on.get() else f'전체 표시 · {len(self.cycle_ids)}개 Cycle 기록')
        self.write_diag(blocks if blocks else '분석 옵션 OFF 또는 선택된 분석 결과 없음.')
        self.ai_summary='\n'.join(f'시료 {i+1} | {b[2].protocol if b[2] else "미지정"} | 측정점 {b[1].included} | 곡선 {len(b[1].curves)} | '+(' / '.join([f'기록 Cycle {len(b[2].cycles)}, 양방향 {len(b[2].paired)}',*[m.key+": "+m.text for m in b[2].metrics],*[f'{e.kind} C{e.cycle} {e.reason}' for e in b[2].events[:20]]]) if b[2] else '분석 옵션 미적용') for i,b in enumerate(bundle))
        if blocks:self.lower.select(self.diag_tab)
        self.status.set('미리보기 완료 · 분석은 전체 기록 기준이며 확정 진단 아님.' if allcurves else '선택된 Cycle 없음 · 체크를 선택하세요.')
    def copy_ai(self):
        if not self.ai_summary:return self.error('먼저 분석 옵션을 켜고 미리보기를 실행하세요.')
        self.root.clipboard_clear();self.root.clipboard_append('배터리 데이터의 관찰, 가능성, 검증 실험을 간단히 정리. 단락/CCD 확정 금지.\n'+self.ai_summary);self.status.set('진단용 수치 요약 복사 완료. ChatGPT 채팅에 붙여넣으세요.')
    def run_ai(self):
        if self.busy or self.ai_busy:return
        try:
            settings=self.settings();model=self.ai_model.get().strip();protocol=self.protocol.get();polarity=self.polarity.get();area=float(self.area.get() or 0); thresholds=(float(self.hard_mv.get()),float(self.drop_pct.get()),int(self.window.get()),float(self.hard_drop.get()),float(self.noise_mv.get()),int(self.noise_jumps.get()))
            if not model or not math.isfinite(area) or area<0:raise ValueError('모델/면적 설정을 확인하세요.')
            sources=list(self.sources) if self.multi.get() else [(None,settings,self.analysis_mapping(),'')]
            if not sources:raise ValueError('비교 목록이 비어 있습니다.')
        except Exception as e:self.error(e);return
        revision=self.render_revision;self.ai_busy=True;self.status.set('AI용 로컬 수치 요약 계산 중… (아직 외부 전송 안 함)')
        def job():
            try:
                blocks=[]
                for i,(_,ss,mapping,_) in enumerate(sources):
                    args=ss[0];stamp=os.stat(args[0]).st_mtime_ns;aa=cached_analysis(stamp,args[0],args[1],args[4],mapping,thresholds,protocol in METAL_PROTOCOLS,protocol,polarity,area,tuple(METRICS))
                    lines=[f'시험 유형 {protocol} / 원본 기록 {aa.nrows}행 / 전류 단위 {mapping[7]} / 면적 {area if area else "미지정"} cm²',f'Cycle {len(aa.cycles)}개, Plating/Stripping 양쪽 관찰 '+(str(len(aa.paired)) if mapping[1] is not None else '미확인')+' (완료 미확정)',aa.method,aa.note]
                    lines += [METRICS[m.key]+': '+m.text for m in aa.metrics]
                    lines += [f'Hard 후보 {sum(e.kind.startswith("Hard") for e in aa.events)} / Soft 후보 {sum(e.kind.startswith("Soft") for e in aa.events)} (미검출은 무단락 증거 아님)']
                    lines += [f'{e.kind} C{e.cycle} 행 {e.row}: {e.reason}' for e in aa.events[:12]]
                    blocks.append(f'시료 {i+1}\n'+'\n'.join(lines))
                summary='\n\n'.join(blocks);summary+=f'\nShort 탐색 기준: Hard ≤{thresholds[0]} mV, Hard 감소 {thresholds[3]}%, Soft 감소 {thresholds[1]}%, 창 {thresholds[2]}점, 노이즈 {thresholds[4]} mV / {thresholds[5]}회. EIS/운전 종료 로그 없음.'
                self.events.put(('ai_ready',revision,model,protocol,summary[:24000]))
            except Exception as e:self.events.put(('ai_error',str(e)))
        threading.Thread(target=job,daemon=True).start()
    def update_key_status(self):
        try:
            key=self.session_key or load_key() or os.environ.get('GEMINI_API_KEY')
            self.key_status.set('키: 등록됨 (••••) · 반복 입력 불필요' if key else '키: 미등록')
        except Exception:self.key_status.set('키: 읽기 실패 · 변경/삭제 필요')
    def register_key(self,parent=None):
        key=simpledialog.askstring('Gemini API 키','Google AI Studio에서 발급한 키를 붙여넣으세요.',show='*',parent=parent or self.root)
        if not key or not key.strip():return None
        key=key.strip();self.session_key=key
        if messagebox.askyesno('키 저장','이 Windows 계정에 암호화하여 저장할까요?\n아니오: 이번 실행 중에만 사용',parent=parent or self.root):
            try:save_key(key)
            except Exception:self.status.set('키 저장 실패 · 이번 실행 중에만 사용')
        else:
            # Explicitly choosing session-only should not silently re-use the old saved key next launch.
            try:delete_key()
            except Exception:self.status.set('이전 저장 키 삭제 실패 · 키 삭제 버튼 확인')
        self.update_key_status();return key
    def forget_key(self):
        if not messagebox.askyesno('키 삭제','이 프로그램에 저장한 Gemini API 키를 삭제할까요?'):return
        try:delete_key();self.session_key=None;self.update_key_status();self.status.set('저장 키 삭제 완료. Google AI Studio의 키 자체는 폐기되지 않습니다.')
        except Exception as e:self.error(e)
    def confirm_ai(self,revision,model,protocol,summary):
        # Show the exact bounded payload before any network call.
        w=tk.Toplevel(self.root);w.title('AI 진단 · 전송 내용 확인');w.geometry('710x570');w.configure(bg=BG);w.transient(self.root);w.grab_set()
        ttk.Label(w,text='Gemini API로 아래 익명 수치 요약을 전송합니다.',font=('Malgun Gothic' if sys.platform=='win32' else 'NanumGothic',12,'bold')).pack(anchor='w',padx=12,pady=8)
        ttk.Label(w,text='원본 Excel·파일명 미전송 / 무료 API 데이터 활용 가능 / 연구실 보안 확인',wraplength=660).pack(anchor='w',padx=12,pady=(0,5))
        f=ttk.Frame(w);f.pack(fill='both',expand=True,padx=12,pady=4);t=tk.Text(f,bg=FIELD,fg=INK,wrap='word',padx=8,pady=6);t.pack(side='left',fill='both',expand=True);bar=ttk.Scrollbar(f,command=t.yview);bar.pack(side='right',fill='y');t.configure(yscrollcommand=bar.set);t.insert('1.0',summary);t.configure(state='disabled')
        r=ttk.Frame(w);r.pack(fill='x',padx=12,pady=10)
        def cancel():self.ai_busy=False;w.destroy();self.status.set('AI 진단 취소 · 외부 전송 없음')
        def send():
            try:key=self.session_key or load_key() or os.environ.get('GEMINI_API_KEY')
            except Exception:key=None
            if not key:key=self.register_key(w)
            if not key:return
            w.destroy();self.status.set('AI 진단 요청 중… (다른 작업 가능)')
            def job():
                try:self.events.put(('ai_done',revision,diagnose(key,model,protocol,summary)))
                except Exception as e:self.events.put(('ai_error',str(e)))
            threading.Thread(target=job,daemon=True).start()
        ttk.Button(r,text='취소',command=cancel).pack(side='left',expand=True,fill='x',padx=(0,6));ttk.Button(r,text='동의 후 AI 진단',style='Primary.TButton',command=send).pack(side='left',expand=True,fill='x');w.protocol('WM_DELETE_WINDOW',cancel)
    def poll(self):
        try:
            while True:
                event=self.events.get_nowait();tag=event[0]
                if tag=='error':self.set_busy(False);self.error(event[1])
                elif tag=='preview':
                    _,bundle,settings,export,flags=event
                    try:
                        self.full_bundle=bundle;self.last_settings=settings;self.last_flags=flags;self.update_cycle_ids(bundle);short,count,filtered,selected=flags
                        if filtered:selected={k for k,v in self.cycle_vars.items() if v.get()}
                        view=self.view_bundle(bundle,filtered,selected)
                        self.render(view,settings,(short,count,filtered,selected));self.set_busy(False)
                        if self.open_cycles_after:
                            self.open_cycles_after=False
                            if self.cycle_ids:self.open_cycle_picker()
                            else:self.status.set('Cycle 번호 또는 유효 전류 열이 필요합니다.')
                        if export:self.send_origin(self.result,settings)
                    except Exception as e:self.set_busy(False);self.error(e)
                elif tag=='progress':self.status.set(event[1])
                elif tag=='origin_done':
                    _,book,graph,count,warnings=event;self.set_busy(False);self.connection.set(f'Origin 곡선 확인 · {count}개');self.status.set(f'완료: {graph} / 곡선 {count}개');messagebox.showinfo('Origin Plot 완료',f'워크북: {book}\n그래프: {graph}\n확인된 곡선: {count}개'+('\n일부 서식 명령 실패: 로그 확인' if warnings else '\n그룹/범례의 실제 서식은 Origin에서 확인하세요.'))
                elif tag=='origin_error':self.set_busy(False);self.connection.set('Origin 그래프 생성 실패');self.error(event[1])
                elif tag=='ai_ready':self.confirm_ai(*event[1:])
                elif tag=='ai_done':
                    self.ai_busy=False;_,rev,text=event;self.diag_text.configure(state='normal');self.diag_text.insert('end','AI 진단 (Gemini API)'+(' · 이전 미리보기 기준' if rev!=self.render_revision else '')+'\n','title');self.diag_text.insert('end',text+'\n','bullet');self.diag_text.configure(state='disabled');self.lower.select(self.diag_tab);self.status.set('AI 진단 완료 · 추정 결과')
                elif tag=='ai_error':self.ai_busy=False;self.error(event[1])
        except queue.Empty:pass
        self.root.after(100,self.poll)
    def open_log(self):
        if origin_bridge.LOG.exists():
            if sys.platform=='win32': os.startfile(str(origin_bridge.LOG))
            else: self.status.set(str(origin_bridge.LOG))
        else: self.status.set('아직 Origin 진단 로그가 없습니다.')
    def send_origin(self,res,settings):
        if not res.curves:return self.error('전송할 곡선이 없습니다. Cycle을 선택하세요.')
        self.set_busy(True)
        group=self.group_on.get();legend=self.legend_on.get()
        def job():
            initialized=False
            try:
                if sys.platform=='win32':
                    import pythoncom;pythoncom.CoInitialize();initialized=True
                app=origin_bridge.connect();out=origin_bridge.send(app,res.curves,*settings[1:],progress=lambda s:self.events.put(('progress',s)),group=group,legend=legend);self.events.put(('origin_done',*out));del app
            except Exception as e:self.events.put(('origin_error',f'Origin 연동 실패: {e}\n원본 Excel은 변경되지 않았습니다. Origin에 일부 새 창이 생성되었을 수 있습니다.'))
            finally:
                if initialized:pythoncom.CoUninitialize()
        threading.Thread(target=job,daemon=True).start()
    def save_png(self):
        if self.result is None: return self.error('먼저 미리보기를 실행하세요.')
        p=filedialog.asksaveasfilename(defaultextension='.png',filetypes=[('PNG','*.png')]);
        if p: self.fig.savefig(p,dpi=300,bbox_inches='tight'); self.status.set(f'PNG 저장: {p}')

if __name__=='__main__':
    root=tk.Tk(); app=App(root)
    if len(sys.argv)>1: app.open_path(sys.argv[1])
    root.mainloop()
