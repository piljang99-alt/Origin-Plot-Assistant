"""Conservative voltage/current screening, not a validated short diagnosis."""
from dataclasses import dataclass
from collections import Counter
import numpy as np
from openpyxl import load_workbook
from plot_core import number, Curve

@dataclass
class Event:
    kind: str
    row: int
    cycle: int
    before: float
    after: float
    reason: str

@dataclass
class Analysis:
    cycles: dict  # chronological cycle id -> (first Excel row, last Excel row)
    paired: set
    events: list
    note: str
    method: str
    nrows: int


def analyze(path,sheet,header,voltage,current,cycle_col=None,deadband=0.,voltage_scale=1.,hard_mv=5.,drop_pct=40.,window=6,short=False,hard_drop_pct=90.,raw_array=None,noise_mv=5.,noise_jumps=3):
    if not np.isfinite([deadband,voltage_scale,hard_mv,drop_pct]).all() or deadband<0 or voltage_scale<=0 or hard_mv<=0 or not 0<drop_pct<100 or not 3<=window<=200 or not np.isfinite(noise_mv) or noise_mv<=0 or not 2<=noise_jumps<=50 or not 0<hard_drop_pct<100:
        raise ValueError('분석 임계값을 확인하세요 (점수 3 이상, 감소율 0~100%).')
    cols=[j for j in (voltage,current,cycle_col) if j is not None]
    if not cols: return Analysis({},set(),[],'전류 또는 Cycle 열 필요','판정 보류',0)
    if raw_array is None:
        wb=load_workbook(path,read_only=True,data_only=True)
        try:
            ws=wb[sheet];raw=[]
            def v(row,j): return number(row[j]) if j is not None and j<len(row) else None
            for row in ws.iter_rows(min_row=header+1,max_col=max(cols)+1,values_only=True):
                raw.append(tuple(np.nan if (x:=v(row,j)) is None else x for j in (voltage,current,cycle_col)))
        finally:wb.close()
        raw_array=np.asarray(raw,dtype=float).reshape(-1,3)
    if not len(raw_array):return Analysis({},set(),[],'유효 데이터 없음','판정 보류',0)
    voltage_values,cur,ids=raw_array.T; voltage_values=voltage_values*voltage_scale;n=len(raw_array);startrow=header+1
    sign=np.where(cur>deadband,1,np.where(cur< -deadband,-1,0)); cycle=np.zeros(n,dtype=int); paired=set(); notes=[]
    if cycle_col is not None:
        valid=np.isfinite(ids)&(ids>=0)&(ids==np.floor(ids))&(ids<1e9)
        # explicit zero commonly means formation/rest; retain as cycle 0 if active or current absent
        cycle=np.full(n,-1,dtype=int);cycle[valid]=ids[valid].astype(int)
        method='원본 Cycle 번호'
        if current is not None:
            paired=set(map(int,np.intersect1d(cycle[(cycle>=0)&(sign==1)],cycle[(cycle>=0)&(sign==-1)])))
        notes.append('원본 Cycle ID 사용. 종료 조건 충족 여부는 별도 로그 필요.')
        if not valid.any():notes.append('유효한 정수 Cycle ID 없음.')
    elif current is not None:
        cycle=np.full(n,-1,dtype=int); step=0; prev=0
        for i,s in enumerate(sign):
            if s:
                if s!=prev: step+=1; prev=s
                k=(step+1)//2; cycle[i]=k
                if step%2==0: paired.add(k)
            elif np.isfinite(cur[i]) and step: cycle[i]=(step+1)//2
        method='전류 부호 교대 추정'
        notes.append('서로 반대인 두 전류 방향을 한 cycle로 묶음. Rest 제외 후 교대 가정; CV/CCD 등 복합 스케줄은 Cycle 열 권장.')
    else:
        cycle=np.full(n,-1,dtype=int); method='판정 보류'; notes.append('Cycle 또는 전류 열이 필요합니다.')
    cycles={}
    for i,k in enumerate(cycle):
        if k<0:continue
        k=int(k); r=startrow+i
        if k not in cycles:cycles[k]=(r,r)
        else:cycles[k]=(cycles[k][0],r)
    # explicit cycle IDs must not recur in disjoint blocks (filter ranges would be ambiguous)
    if cycle_col is not None:
        for k,(f,l) in cycles.items():
            if np.any((cycle[f-startrow:l-startrow+1]!=k)&(cycle[f-startrow:l-startrow+1]>=0)):
                raise ValueError('Cycle ID가 비연속적으로 재사용됩니다. 전류 부호 추정 또는 올바른 Cycle 열을 선택하세요.')
    events=[]
    if short:
        if voltage is None or current is None or not np.any(sign): notes.append('Short 판정 보류: 전압(V 또는 mV)과 유효한 부호 있는 전류 필요.')
        else:
            if not np.any(np.isfinite(voltage_values)&(sign!=0)):notes.append('Short 판정 보류: 유효 전압/전류가 겹치는 측정점 없음.')
            events=detect(voltage_values,cur,sign,cycle,startrow,hard_mv/1000,drop_pct/100,window,hard_drop_pct/100,noise_mv/1000,noise_jumps)
            notes.append('Short: 일정 전류에서 전압 급락·회복·반복 노이즈·지속 저전압 탐색. 미검출은 무단락 보증 아님. EIS 등 검증 필요.')
    return Analysis(cycles,paired,events,' '.join(notes),method,n)


def detect(v,cur,sign,cycle,startrow,hard,drop,w,hard_drop=.9,noise=.005,jumps=3):
    """Screening only. Raw samples; no inference from rest or switching edges.
    Detect sustained drops, brief recurring dips/chatter and phase-to-phase collapse.
    A persistent near-zero tail at comparable current is a hard candidate, not proof.
    """
    from numpy.lib.stride_tricks import sliding_window_view
    n=len(v); av=np.abs(v); events=[]; phases=[]; i=0
    while i<n:
        if not sign[i] or not np.isfinite(v[i]) or not np.isfinite(cur[i]):i+=1;continue
        j=i+1;ref=abs(cur[i]);sg=sign[i]
        while j<n and sign[j]==sg and np.isfinite(v[j]) and np.isfinite(cur[j]) and abs(abs(cur[j])-ref)<=max(ref*.05,1e-15):j+=1
        if j-i>=2*w+2:phases.append((i,j,ref,sg))
        i=j
    minbase=max(2*hard,noise,0.008)
    history={-1:[],1:[]}; hard_found=False
    def emit(kind,k,base,after,why):
        events.append(Event(kind,int(startrow+k),int(cycle[k]),float(base),float(after),why))
    def hard_tail(k,ref,base):
        if base<minbase:return False
        ok=(sign[k:]!=0)&np.isfinite(av[k:])&(np.abs(np.abs(cur[k:])-ref)<=max(ref*.05,1e-15))
        z=av[k:][ok]
        if len(z)<max(2*w,12) or len(z[-w:])<w:return False
        low=(z<=hard)&(z<=base*(1-hard_drop)+1e-12)
        recover=z>=base*.5
        sums=np.r_[0,np.cumsum(recover)]
        return bool(low.mean()>=.90 and low[-w:].all() and not np.any(sums[w:]-sums[:-w]>=w))
    for phase_num,(f,l,ref,sg) in enumerate(phases):
        if hard_found:break
        arr=av[f:l]; size=len(arr)
        # The first plating phase can include OCV-to-Li-potential and nucleation transients.
        # Exclude a bounded initial portion, with a shorter guard for later phases.
        guard=max(w,min(100 if phase_num==0 else 30,int(np.ceil(size*(.02 if phase_num==0 else .01)))))
        guard=min(guard,size-w-1)
        # Ignore initial switching samples; compare with earlier same-direction/current plateau.
        prev=next((base for oldref,base in reversed(history[sg]) if abs(oldref-ref)<=max(ref*.05,1e-15)),None)
        mid=arr[guard:max(guard+1,size-2)];typ=float(np.median(mid))
        candidates=[] # local index, baseline, observed voltage, reason
        if prev is not None and prev>=minbase and size>=guard+w and np.median(arr[guard:guard+w])<=prev*(1-drop):
            candidates.append((guard,prev,float(np.median(arr[guard:guard+w])), '이전 동일 전류 Cycle 대비 전압 감소'))
        # Adjacent rolling windows: exact sample resolution, not every 5th point.
        med=np.median(sliding_window_view(arr,w),axis=1)
        ks=np.arange(guard+w,size-w+1); bases=med[ks-w]; aft=med[ks]; low=(bases>=minbase)&(aft<=bases*(1-drop))
        for pos in np.flatnonzero(low):
            k=int(ks[pos]);base=float(bases[pos]);after=float(aft[pos]);segment=arr[k:k+w]
            if np.count_nonzero(segment<=base*(1-drop))<max(2,int(np.ceil(.65*w))):continue
            # Require near-onset drop, not a smooth drift or a window whose drop begins much later.
            below=np.flatnonzero(segment<=base*(1-drop));onset=k+int(below[0])
            if onset>=size-2:continue
            candidates.append((onset,base,after,'일정 전류에서 전압 급락'))
        # Short-lived repeated dips and large alternating jumps (voltage chatter).
        # Compare raw signed voltage jumps inside a phase, not across charge/discharge switching.
        dv=np.diff(v[f:l]); span=max(2*w,2*jumps+2)
        if len(dv)>=span+guard:
            # Pre-screen by cheap rolling count of jumps; quantiles only at candidates.
            jump_count=np.r_[0,np.cumsum(np.abs(dv)>=noise)]
            starts=np.arange(guard,len(dv)-span+1,max(1,span//4))
            starts=starts[jump_count[starts+span]-jump_count[starts]>=jumps]
            for k in starts:
                z=dv[k:k+span]; baseline=float(np.median(arr[max(guard,k-w):k+1])); local=arr[k:k+span+1]
                # local high reference avoids missing chatter already in progress
                high=max(baseline,float(np.quantile(local,.8)))
                level=max(noise,high*.20)
                up=np.flatnonzero(z>=level);down=np.flatnonzero(z<=-level)
                jj=np.flatnonzero(np.abs(z)>=level)
                alt=np.count_nonzero(np.sign(z[jj[1:]])!=np.sign(z[jj[:-1]])) if len(jj)>1 else 0
                if len(jj)>=jumps and len(up) and len(down) and alt>=2 and np.ptp(v[f+k:f+k+span+1])>=2*noise:
                    point=k+int(jj[0])+1
                    candidates.append((point,max(high,minbase),float(arr[point]),'반복 전압 급변/회복 (노이즈·접촉 불량도 가능)'))
            # Short dips that recover within a few samples: two or more independent dips.
        if len(ks):
            localbase=med[ks-w]; d=(localbase>=minbase)&(arr[ks]<=localbase*(1-drop))
            starts=np.flatnonzero(d & ~np.r_[False,d[:-1]])
            for q in starts:
                k=int(ks[q]);base=float(localbase[q]);end=min(size,k+max(2*w,6)); tail=arr[k:end]
                if len(tail)>1 and np.any(tail[1:]>=base*.75) and np.min(tail)<=base*(1-drop):
                    # One isolated ADC spike is not enough; require 2 low samples or another dip nearby.
                    if np.count_nonzero(tail<=base*(1-drop))>=2:
                        candidates.append((k,base,float(arr[k]),'짧은 전압 급락 후 회복'))
        candidates.sort(key=lambda x:x[0]); last_soft=-10**9; soft_count=0; hard_checks=[]
        for k,base,after,why in candidates:
            global_k=f+k
            # Near-zero persistent collapse can follow an earlier soft event in the same phase.
            if av[global_k]<=hard and after<=hard and after<=base*(1-hard_drop)+1e-12 and global_k+w<=l and np.count_nonzero(av[global_k:global_k+w]<=hard)>=max(2,int(np.ceil(.8*w))) and (not hard_checks or global_k-hard_checks[-1]>=w):
                hard_checks.append(global_k)
                if hard_tail(global_k,ref,base):
                    emit('Hard short 의심',global_k,base,after,f'|V| {base*1000:.1f}→{after*1000:.1f} mV; 기록 끝까지 저전압 지속 (비슷한 전류)');hard_found=True;break
            if k-last_soft<max(3*w,span if len(dv)>=span+guard else 3*w) or soft_count>=2:continue
            # Avoid classifying unchanged low-voltage continuation in later phases repeatedly.
            if why.startswith('이전') and events and events[-1].row>=startrow+f-w:continue
            emit('Soft short 의심',global_k,base,after,f'{why}; |V| {base*1000:.1f}→{after*1000:.1f} mV');last_soft=k;soft_count+=1
        history[sg].append((ref,typ))
    return sorted(events,key=lambda e:e.row)


def before_short_cycles(analysis,kind):
    """Strictly exclude the entire first event cycle. None = filter cannot be applied."""
    event=next((e for e in sorted(analysis.events,key=lambda x:x.row) if e.kind.startswith(kind)),None)
    if event is None:return None, f'{kind} short 의심 미검출 → 전체 기록 유지 (무단락 보증 아님)'
    if event.cycle not in analysis.cycles:return None,f'{kind} short 의심 C 번호 미확인 → 필터 보류'
    first=analysis.cycles[event.cycle][0]
    ids={k for k,(_,end) in analysis.cycles.items() if end<first}
    return ids,f'최초 {kind} short 의심 Cycle {event.cycle} 제외 · 이전 {len(ids)}개 Cycle 표시 대상'

def parse_cycles(text):
    out=set()
    for token in text.split(','):
        token=token.strip()
        if not token:continue
        p=token.split('-')
        if len(p)==1 and p[0].isdigit():out.add(int(p[0]))
        elif len(p)==2 and all(x.strip().isdigit() for x in p):
            a,b=map(int,p)
            if a>b or b-a>100000:raise ValueError('Cycle 범위를 확인하세요.')
            out.update(range(a,b+1))
        else:raise ValueError('Cycle 입력 예: 1,5,10-15')
    if not out:raise ValueError('표시할 Cycle을 입력하세요.')
    return out


def filter_curves(curves,analysis,selected):
    if not analysis.cycles:raise ValueError('Cycle 선택에는 유효한 전류 또는 Cycle 열이 필요합니다.')
    out=[]; intervals=sorted((a,b,k) for k,(a,b) in analysis.cycles.items() if k in selected)
    from bisect import bisect_left
    ends=[b for a,b,k in intervals]
    for c in curves:
        for idx in range(bisect_left(ends,c.first_row),len(intervals)):
            a,b,k=intervals[idx]
            if a>c.last_row:break
            lo=max(a,c.first_row);hi=min(b,c.last_row)
            if lo>hi:continue
            if len(c.x)!=c.last_row-c.first_row+1:raise ValueError('곡선의 원본 행 대응 불일치')
            u=lo-c.first_row;z=hi-c.first_row+1
            out.append(Curve(f'C{k} · {c.name}',c.x[u:z],c.y[u:z],lo,hi,c.ycol,c.color))
    return out
