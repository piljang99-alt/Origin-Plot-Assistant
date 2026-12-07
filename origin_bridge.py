"""Origin 9 bridge using the legacy ApplicationSI surface and LabTalk plotxy."""
import sys, re, uuid, logging
from pathlib import Path
from datetime import datetime
from plot_core import Curve
PLOT_IDS={'Line':200,'Scatter':201,'Line + Symbol':202}
TEMPLATES={'Line':'line','Scatter':'scatter','Line + Symbol':'linesymb'}
LOG=Path.home()/'OriginPlotAssistant_logs'/'origin.log'

def log(s):
    try:
        LOG.parent.mkdir(exist_ok=True)
        with LOG.open('a',encoding='utf-8') as f: f.write(f'{datetime.now().isoformat(timespec="seconds")} {s}\n')
    except OSError: pass

def connect():
    if sys.platform!='win32': raise RuntimeError('Origin 연동은 Windows에서만 가능합니다.')
    import win32com.client.dynamic
    try:
        log('00 / COM connection: Origin.ApplicationSI')
        app=win32com.client.dynamic.Dispatch('Origin.ApplicationSI')
        app.Visible=1
        if not app.Execute('opaProbe=123;'): raise RuntimeError('Origin LabTalk 실행 실패')
        if abs(read_var(app,'opaProbe')-123)>0.001: raise RuntimeError('Origin LabTalk 응답 검증 실패')
        log('COM + LabTalk handshake OK')
        return app
    except Exception as e:
        log(f'COM handshake failed: {e!r}'); raise RuntimeError(f'00 / Origin COM 및 LabTalk 연결\n{e}\n진단 로그: {LOG}') from e

def read_var(app,name):
    # LTVar is a parameterized COM property, not always exposed as a method.
    try: return float(app.LTVar(name))
    except Exception as first:
        try:
            obj=app._oleobj_; did=obj.GetIDsOfNames('LTVar')
            return float(obj.Invoke(did,0,2,True,name))
        except Exception:
            try: return float(app.GetLTVar(name))
            except Exception: raise first

def safe_label(s):
    return ''.join(ch if (ch.isalnum() or ch in ' -–—−_()./,+:[]|µμ²³⁻¹·') else ' ' for ch in str(s))[:150].strip()

def page_name(s):
    if not isinstance(s,str) or not re.fullmatch(r'[A-Za-z][A-Za-z0-9_]*',s): raise RuntimeError(f'Origin 페이지 이름 확인 실패: {s!r}')
    return s

def sample_ranges(curves):
    """Contiguous 1-based plot ranges; equal display names never merge samples."""
    out=[]
    for i,c in enumerate(curves,1):
        key=c.sample_id if c.sample_id>=0 else ('unassigned',i)
        if out and out[-1][0]==key:
            k,lo,_,name=out[-1];out[-1]=(k,lo,i,name)
        else:out.append((key,i,i,c.sample_name or c.name))
    return out

def legend_command(ranges):
    text=r'\n'.join(r'\l('+str(lo)+') '+(safe_label(name) or 'Sample '+str(lo)) for _,lo,_,name in ranges)
    return 'label -sl -sa -n legend "'+text+'";'

def send(app,curves,xlabel,ylabel,kind='Line',limits=(None,None,None,None),progress=lambda s:None,*,group=True,legend=True):
    if not curves: raise ValueError('유효한 곡선이 없습니다.')
    if len(curves)>500: raise ValueError('곡선 500개 초과: 분리 조건을 확인하세요.')
    token=uuid.uuid4().hex[:7]; stage='시작'; book=graph=''; warnings=[]
    def step(s):
        nonlocal stage
        stage=s; progress(s); log(s)
    def execute(cmd,context=None):
        log(f'Execute {context}: {cmd[:350]}')
        ok=app.Execute(cmd,context) if context else app.Execute(cmd)
        if not ok: raise RuntimeError(f'LabTalk 실행 실패: {cmd[:180]}')
    def count():
        execute('layer -c; opaPlotCount=count;',graph)
        return int(read_var(app,'opaPlotCount'))
    try:
        step('01 / Origin 워크북 생성')
        book=page_name(app.CreatePage(2,'OPAData'+token,'origin'))
        target=book # official CreatePage/PutWorksheet example uses the page name
        step('02 / X–Y 열 및 행 준비')
        execute(f'wks.ncols={2*len(curves)}; wks.nrows={max(len(c.x) for c in curves)};',book)
        # No Columns(), FindWorksheet(), NewDataRange(), DataPlots.Add() calls.
        for i,c in enumerate(curves):
            step(f'03 / 데이터 전송 {i+1}/{len(curves)}')
            # True 2D row-major SAFEARRAY, bounded chunks; preserve original X/Y pairs.
            for start in range(0,len(c.x),10000):
                data=tuple(zip(c.x[start:start+10000],c.y[start:start+10000]))
                try:
                    ok=app.PutWorksheet(target,data,start,2*i)
                except Exception as e:
                    log(f'2D SAFEARRAY fallback: {e}'); ok=False
                if not ok:
                    for j,vals in enumerate((c.x,c.y)):
                        if not app.PutWorksheet(target,tuple(vals[start:start+10000]),start,2*i+j):
                            raise RuntimeError(f'PutWorksheet 실패: {i+1}번째 곡선, {start+1}번째 점')
            # Verify actual first/last values using LabTalk; do not trust only COM bool.
            a,b=2*i+1,2*i+2; n=len(c.x)
            execute(f'opaXFirst=col({a})[1]; opaYFirst=col({b})[1]; opaXLast=col({a})[{n}]; opaYLast=col({b})[{n}];',book)
            for var,v in zip(('opaXFirst','opaYFirst','opaXLast','opaYLast'),(c.x[0],c.y[0],c.x[-1],c.y[-1])):
                import math
                if not math.isclose(read_var(app,var),v,rel_tol=1e-8,abs_tol=1e-12): raise RuntimeError(f'전송값 불일치: {var}, curve {i+1}')
            # Labels are optional, not required for explicit XY plotting.
            try: execute(f'wks.col{a}.type=4; wks.col{b}.type=1; wks.col{a}.lname$="{safe_label(xlabel)}"; wks.col{b}.lname$="{safe_label(c.name)}";',book)
            except Exception as e: warnings.append(f'열 서식 {i+1}: {e}')
        step('04 / Origin 그래프 생성')
        graph=page_name(app.CreatePage(3,'OPAGraph'+token,TEMPLATES[kind]))
        for i,c in enumerate(curves):
            step(f'05 / 그래프 곡선 추가 {i+1}/{len(curves)}')
            a,b=2*i+1,2*i+2
            typ=PLOT_IDS[kind] if len(c.x)>1 else 201
            execute(f'plotxy iy:=[{book}]1!({a},{b})[1:{len(c.x)}] plot:={typ} ogl:=[{graph}]1! rescale:=0 legend:=0;',graph)
        step('06 / 실제 Origin 곡선 개수 검증')
        actual=count()
        if actual!=len(curves): raise RuntimeError(f'요청 {len(curves)}개 / 실제 Origin {actual}개. 그래프 미완료.')
        step('07 / 시료별 그룹 및 색상 설정')
        ranges=sample_ranges(curves)
        if group:
            for _,lo,hi,name in ranges:
                if hi>lo:
                    try:
                        execute(f'layer -g {lo} {hi};',graph)
                        execute(f'layer.plot={lo}; set %C -gm 0;',graph)
                    except Exception as e:warnings.append(f'그룹 {lo}–{hi}: {e}')
        for i,c in enumerate(curves,1):
            try:
                if re.fullmatch(r'#[0-9a-fA-F]{6}',c.color):
                    rgb=[int(c.color[t:t+2],16) for t in (1,3,5)]
                    execute(f'layer.plot={i}; set %C -c color({rgb[0]},{rgb[1]},{rgb[2]});',graph)
                if c.sample_id>=0:execute(f'layer.plot={i}; set %C -w {round(float(c.width)*500)};',graph)
            except Exception as e:warnings.append(f'시료 서식 {i}: {e}')
        if count()!=actual:raise RuntimeError('그룹화 후 곡선 개수 불일치')
        step('08 / 그래프 축 및 표시 설정')
        cmds=['layer -a;','layer.maxpts=0;',f'label -xb "{safe_label(xlabel)}";',f'label -yb "{safe_label(ylabel)}";']
        for key,v in zip(('x1','x2','y1','y2'),limits):
            if v is not None: cmds.append(f'{key}={float(v):.16g};')
        if not legend: cmds.append('label -r legend;')
        for cmd in cmds:
            try: execute(cmd,graph)
            except Exception as e: warnings.append(str(e))
        if legend:
            try:
                execute(legend_command(ranges),graph)
                execute('legend.x=layer.x.to-legend.dx/2-0.02*(layer.x.to-layer.x.from); legend.y=layer.y.to-legend.dy/2-0.02*(layer.y.to-layer.y.from);',graph)
            except Exception as e:warnings.append(f'Legend: {e}')
        try: execute(f'win -a {graph};')
        except Exception as e: warnings.append(str(e))
        log(f'SUCCESS {book} {graph}: {actual} plots; warnings={warnings}')
        return book,graph,actual,warnings
    except Exception as e:
        msg=f'{stage}\n{e}\nOrigin 창: {book or "미생성"} / {graph or "미생성"}\n진단 로그: {LOG}'
        log('FAILED '+msg); raise RuntimeError(msg) from e

def test_plot(app,progress=lambda s:None):
    return send(app,[Curve('Test 1',[0.,1.,2.],[0.,1.,2.],1,3),Curve('Test 2',[0.,1.,2.],[2.,1.,0.],4,6)],'X','Y',progress=progress)
