"""Excel reader and lossless segmentation; no Origin installation required."""
from dataclasses import dataclass
from math import isfinite
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

@dataclass
class Curve:
    name: str
    x: list
    y: list
    first_row: int
    last_row: int
    ycol: int = -1
    color: str = ""
    sample_id: int = -1
    sample_name: str = ""
    width: float = 1.0

@dataclass
class Result:
    curves: list
    included: int
    excluded: int


def number(value):
    if isinstance(value, bool) or value is None: return None
    try:
        v = float(value)
        return v if isfinite(v) else None
    except (ValueError, TypeError, OverflowError):
        return None


def inspect(path, sheet=None, header=1):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        if sheet is None: return names
        ws = wb[sheet]
        # Some cycler exports omit worksheet dimensions. Stream without relying on them.
        sample = list(ws.iter_rows(min_row=max(1,header), max_row=max(1,header)+5, values_only=True))
        if not sample: raise ValueError('선택한 시트에 데이터가 없습니다.')
        n = max((i+1 for row in sample for i,v in enumerate(row) if v is not None), default=0)
        if not n: raise ValueError('헤더 행과 데이터 위치를 확인하세요.')
        names = [str(sample[0][i]).strip() if header and i < len(sample[0]) and sample[0][i] is not None else '' for i in range(n)]
        labels = [f'{get_column_letter(i+1)} | {name or "(제목 없음)"}' for i,name in enumerate(names)]
        return labels, names, sample[1:] if header else sample
    finally: wb.close()


def read_curves(path, sheet, xcol, ycols, header=1, mode='continuous', current=None,
                factor=1., drop=0., deadband=0.):
    if not ycols or xcol in ycols: raise ValueError('X와 Y 열을 서로 다르게 선택하세요.')
    if mode=='current' and current is None: raise ValueError('전류 열을 선택하세요.')
    if not isfinite(factor) or factor<=0 or not isfinite(drop) or drop<0 or not isfinite(deadband) or deadband<0: raise ValueError('배율은 양수, 임계값은 0 이상이어야 합니다.')
    wb=load_workbook(path, read_only=True, data_only=True)
    try:
        ws=wb[sheet]
        rawhead=next(ws.iter_rows(min_row=max(1,header),max_row=max(1,header),values_only=True),()) if header else ()
        names=[str(rawhead[j]) if j<len(rawhead) and rawhead[j] is not None else get_column_letter(j+1) for j in ycols]
        states=[dict(x=[],y=[],first=0,last=0,prev=None,sign=None,seq=0) for _ in ycols]
        groups=[[] for _ in ycols]; included=excluded=0
        def flush(k):
            s=states[k]
            if s['x']:
                s['seq']+=1
                name=names[k] if mode=='continuous' and s['seq']==1 else f"{names[k]} / {s['seq']:02d}" + ((' (-I)' if s['sign']==-1 else ' (+I)') if mode=='current' else '')
                groups[k].append(Curve(name,s['x'],s['y'],s['first'],s['last'],ycols[k]))
            s.update(x=[],y=[],first=0,last=0,prev=None,sign=None)
        def val(row,j): return number(row[j]) if j is not None and j<len(row) else None
        maxcol=max([xcol,*ycols]+([current] if mode=='current' else []))+1
        for ri,row in enumerate(ws.iter_rows(min_row=header+1,max_col=maxcol,values_only=True),header+1):
            x=val(row,xcol); cur=val(row,current) if mode=='current' else None
            sign=(1 if cur>deadband else -1 if cur<-deadband else 0) if cur is not None else None
            for k,j in enumerate(ycols):
                y=val(row,j); s=states[k]
                if x is None or y is None or (mode=='current' and not sign):
                    flush(k); excluded+=1; continue
                reset=s['prev'] is not None and s['prev']-x>drop
                if s['x'] and ((mode=='reset' and reset) or (mode=='current' and (s['sign']!=sign or reset))): flush(k)
                if not s['x']: s['first']=ri
                s['x'].append(x*factor); s['y'].append(y); s['last']=ri; s['prev']=x; s['sign']=sign; included+=1
        for k in range(len(ycols)): flush(k)
        curves=[c for g in groups for c in g]
        if not curves: raise ValueError('선택한 열에서 유효한 숫자 X–Y 데이터를 찾지 못했습니다.')
        return Result(curves,included,excluded)
    finally: wb.close()
