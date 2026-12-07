"""Local metrics: raw data, explicit units, no fabricated cycle completion or CCD."""
import numpy as np
from openpyxl import load_workbook
from plot_core import number
from dataclasses import dataclass, field
from functools import lru_cache

METRICS={'voltage':'Voltage 범위 (Min/Max)','polar':'Overpotential (|V|)','drift':'Overpotential 변화','time':'Test / Cycling time','charge':'Capacity / CE 참고','ccd':'CCD / Current density','retention':'Capacity retention','asr':'셀 저항 지표 (V/j)'}
PROTOCOLS=('Li | Li symmetric','SUS | Li 무음극 half-cell','Cu | Li 무음극 half-cell','CCD (Li metal)','CCD (SUS | Li 무음극)','CCD (Cu | Li 무음극)','장기 구동 (Li metal)','장기 구동 (SUS | Li 무음극)','장기 구동 (Cu | Li 무음극)','Li metal half / symmetric','Full cell','기타 / 미지정')
METAL_PROTOCOLS=PROTOCOLS[:-2]
CCD_PROTOCOLS=tuple(p for p in PROTOCOLS if p.startswith('CCD'))
CURRENT_UNITS=('미지정','A','mA','µA','A/g','mA/g','A/cm²','mA/cm²')
TIME_UNITS=('미지정','s','min','h','ms')
CAPACITY_UNITS=('미지정','Ah','mAh','Ah/g','mAh/g','Ah/cm²','mAh/cm²')
@dataclass
class Metric:
    key:str
    text:str
    markers:list=field(default_factory=list) # (Excel row, label)

@lru_cache(maxsize=4)
def raw_analysis(stamp,path,sheet,header,vi,ci,ti,cy,qi=None):
    cols=[i for i in (vi,ci,ti,cy,qi) if i is not None]
    if not cols:return np.empty((0,5))
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        def val(row,j):
            x=number(row[j]) if j is not None and j<len(row) else None
            return np.nan if x is None else x
        raw=np.array([[val(row,j) for j in (vi,ci,ti,cy,qi)] for row in wb[sheet].iter_rows(min_row=header+1,max_col=max(cols)+1,values_only=True)],dtype=float).reshape(-1,5)
        raw.setflags(write=False);return raw
    finally:wb.close()

def metrics(path,sheet,header,mapping,a,protocol,polarity,area,enabled,raw=None):
    vi,ci,cy,dead,scale,ti,tu,iu=mapping[:8];qi,qu=mapping[8:] if len(mapping)>8 else (None,"미지정")
    if raw is None:
        import os
        raw=raw_analysis(os.stat(path).st_mtime_ns,path,sheet,header,vi,ci,ti,cy,qi)
    if not raw.size:return [Metric(k,'유효 데이터 없음') for k in enabled]
    v,c,t,_,qraw=raw.T; v=v*scale; n=len(v); r0=header+1; sign=np.where(c>dead,1,np.where(c< -dead,-1,0)); active=sign!=0; validv=np.isfinite(v)&active; m=[]
    def add(key,text,marks=()):
        if key in enabled:m.append(Metric(key,text,list(marks)))
    vv=np.flatnonzero(validv if ci is not None else np.isfinite(v))
    if len(vv):
        lo=vv[np.argmin(v[vv])]; hi=vv[np.argmax(v[vv])]; add('voltage',f'{v[lo]:.4g} ~ {v[hi]:.4g} V'+(' (전류 인가 중)' if ci is not None else ' (전체 기록)'),[(int(lo+r0),'V min'),(int(hi+r0),'V max')])
    else:add('voltage','유효 전압 없음')
    # Use same magnitude and sign phases. Trim edges, exclude variable-current phases.
    edges=np.flatnonzero((sign[1:]!=sign[:-1])|(~np.isfinite(c[1:]))|(np.abs(np.abs(c[1:])-np.abs(c[:-1]))>np.maximum(np.abs(c[:-1])*.05,1e-15)))+1
    spans=[]
    for f,l in zip(np.r_[0,edges],np.r_[edges,n]):
        if l-f<10 or not sign[f]:continue
        trim=max(1,(l-f)//10); ii=np.arange(f+trim,l-trim); ii=ii[np.isfinite(v[ii])&np.isfinite(c[ii])]
        if len(ii)<5:continue
        mag=float(np.median(np.abs(c[ii])))
        if np.any(np.abs(np.abs(c[ii])-mag)>max(mag*.05,1e-15)):continue
        mid=ii[len(ii)//2]; spans.append((int(f),int(l),int(sign[f]),mag,float(np.median(np.abs(v[ii]))),int(mid)))
    if protocol in METAL_PROTOCOLS and spans:
        bits=[]; marks=[]; changes=[]
        for s in (-1,1):
            z=[p for p in spans if p[2]==s]
            if not z:continue
            bits.append(f'{"−I" if s<0 else "+I"} {np.median([p[4] for p in z])*1000:.1f} mV')
            ref=z[0]; comparable=[p for p in z if abs(p[3]-ref[3])<=max(.05*ref[3],1e-15)]
            if len(comparable)>=2:
                end=comparable[-1]; changes.append(f'{"−I" if s<0 else "+I"} {ref[4]*1000:.1f}→{end[4]*1000:.1f} mV');marks.extend([(ref[5]+r0,'Early'),(end[5]+r0,'Late')])
        add('polar',' / '.join(bits)+' (대표 |V|; 실제 과전압은 평형전위 필요)',[(p[5]+r0,'|V|') for p in spans[:2]])
        add('drift',' / '.join(changes) if changes else '동일 전류의 반복 구간 부족',marks)
    else:
        add('polar','Li metal 정전류 시험 및 전압/전류 필요');add('drift','Li metal 동일 전류 반복 구간 필요')
    tf={'s':1/3600,'min':1/60,'h':1,'ms':1/3600000}.get(tu)
    timeok=ti is not None and tf is not None and np.isfinite(t).all() and len(t)>1 and np.all(np.diff(t)>=0) and t[-1]>t[0]
    if timeok:
        dt=np.diff(t)*tf; same=(sign[1:]==sign[:-1])&(sign[:-1]!=0)&np.isfinite(c[:-1])&np.isfinite(c[1:]); total=(t[-1]-t[0])*tf
        add('time',f'기록 {total:.3g} h'+(f' / 전류 인가 ≥ {dt[same].sum():.3g} h (전환 간격 제외)' if ci is not None else ''),[(r0+n-1,'Record end')])
    else:add('time','시간이 순서대로 증가하는 Test time 열과 단위 필요')
    cf={'A':(1000,'mAh'),'mA':(1,'mAh'),'µA':(.001,'mAh'),'A/g':(1000,'mAh/g'),'mA/g':(1,'mAh/g'),'A/cm²':(1000,'mAh/cm²'),'mA/cm²':(1,'mAh/cm²')}.get(iu)
    pairs={}; totals={-1:0.,1:0.}; method=''; unit=''; forward=-1 if polarity.startswith('−') else 1
    if timeok and cf and ci is not None and np.isfinite(c).all():
        q=dt*(np.abs(c[:-1])+np.abs(c[1:]))/2*cf[0]; neg=same&(sign[:-1]<0);pos=same&(sign[:-1]>0); totals={-1:float(q[neg].sum()),1:float(q[pos].sum())};unit=cf[1];method='I·dt 근사 (전환/경계 간격 제외)'
        for k in sorted(a.paired):
            f,l=a.cycles[k];sl=slice(f-r0,l-r0);pairs[k]=(float(q[sl][neg[sl]].sum()),float(q[sl][pos[sl]].sum()))
    elif qi is not None and qu in CAPACITY_UNITS[1:] and ci is not None and np.any(active):
        # Step-local cumulative capacity: only use when it is monotone within each current phase,
        # starts near zero, and every active point has a finite value. No use of global cumulative Q.
        factor=1000 if qu.startswith('Ah') else 1;unit=qu.replace('Ah','mAh',1) if qu.startswith('Ah') else qu
        phase_edges=np.flatnonzero((sign[1:]!=sign[:-1])|((qraw[:-1]>0)&(qraw[1:]<.05*qraw[:-1])))+1
        good=True; segments=[]
        for f,l in zip(np.r_[0,phase_edges],np.r_[phase_edges,n]):
            if not sign[f]:continue
            vals=qraw[f:l]
            if len(vals)<2 or not np.isfinite(vals).all() or np.any(vals<0):good=False;break
            peak=float(vals[-1]);tol=max(1e-12,peak*1e-6);increments=np.diff(vals);posinc=increments[increments>0]
            if peak<=0 or np.any(increments < -tol) or vals[0]>max(peak*.01,2*np.median(posinc) if len(posinc) else 0):good=False;break
            segments.append((int(f),int(l),int(sign[f]),peak*factor))
        if good and segments:
            method='각 구간의 마지막 용량 (0부터 다시 증가하는지 확인)';totals={s:sum(z[3] for z in segments if z[2]==s) for s in (-1,1)}
            for k in sorted(a.paired):
                f,l=a.cycles[k];s0,e0=f-r0,l-r0+1
                valid=[z for z in segments if z[0]>=s0 and z[1]<=e0]
                if valid and {z[2] for z in valid}=={-1,1}:pairs[k]=tuple(sum(z[3] for z in valid if z[2]==s) for s in (-1,1))
    if method:
        qm,qp=totals[-1],totals[1]; ratios=[]
        for k,(x,y) in pairs.items():
            den,num=(x,y) if forward<0 else (y,x)
            if den>0:ratios.append((k,100*num/den,num))
        info=f'−I {qm:.4g} / +I {qp:.4g} {unit}; 누적 {qm+qp:.4g} {unit}'
        if ratios:
            k,ratio,_=ratios[-1];info+=f'; C{k} 용량비 {ratio:.1f}% ({polarity}, 완료 미확정)'
        add('charge',info+' · '+method,[(a.cycles[ratios[-1][0]][1],'Q ratio')] if ratios else [])
        if len(ratios)>=2 and ratios[0][2]>0:
            first,last=ratios[0],ratios[-1];add('retention',f'C{first[0]} {first[2]:.4g} → C{last[0]} {last[2]:.4g} {unit} ({100*last[2]/first[2]:.1f}%, {polarity} 회수 방향 (Stripping 등), 완료 미확정)',[(a.cycles[first[0]][1],'Q first'),(a.cycles[last[0]][1],'Q last')])
        else:add('retention','Plating/Stripping 양쪽 용량이 있는 Cycle 2개 이상 필요')
    else:
        add('charge','시험 시간·전류 단위 또는 0 초기화 용량 열 필요 (판정 보류)');add('retention','구간별 용량 계산 및 Cycle 정보 필요')
    density={'A/cm²':1000,'mA/cm²':1}.get(iu)
    if density is None and area>0:density={'A':1000/area,'mA':1/area,'µA':.001/area}.get(iu)
    if protocol in METAL_PROTOCOLS and density and spans:
        # Whole cell V/j, not isolated EIS or interfacial resistance.
        vals=[p[4]*1000/(p[3]*density) for p in spans if p[3]>0]
        add('asr',f'중앙 {np.median(vals):.3g} Ω·cm² (셀 전체 |V|/|j|, EIS 저항 아님)',[(p[5]+r0,'V/j') for p in spans[:2]])
    else:add('asr','Li metal 시험 + 전류밀도 또는 전극 면적 필요')
    if 'ccd' in enabled:
        if protocol not in CCD_PROTOCOLS or density is None or not np.any(active):add('ccd','CCD 모드 및 면적당 전류 또는 전극 면적 필요')
        else:
            peak=float(np.max(np.abs(c[active]))*density); e=next((e for e in a.events if e.kind.startswith('Hard')),None)
            if e:
                j=abs(c[e.row-r0])*density; prior=[p[3]*density for p in spans if p[1]<=e.row-r0]; lower=max([z for z in prior if z<j*.95],default=None)
                add('ccd',f'Hard 의심 단계 {j:.3g} mA/cm²'+(f' / 이전 관찰 단계 {lower:.3g}' if lower is not None else '')+' · CCD 확정 아님',[(e.row,'CCD?')])
            else:add('ccd',f'최대 인가 {peak:.3g} mA/cm² · CCD 미확정'+(' (Soft 의심 별도 확인)' if a.events else ''))
    return m
