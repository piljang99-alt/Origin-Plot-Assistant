from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import io,json, numpy as np
from openpyxl import Workbook
from test_v04 import make_synthetic
from app import cached_analysis,cached_curves,preview_xy
from metrics import METRICS
from cell_analysis import analyze, filter_curves,before_short_cycles
from ai_diagnosis import diagnose,DEFAULT_MODEL

# 5 cycles. 2: short transient dips + chatter. 4: sustained collapse.
def make_chatter(p):
    wb=Workbook();ws=wb.active;ws.title='chatter';ws.append(['Test time (s)','Voltage (V)','Current (mA)','Cycle'])
    for i in range(1200):
        sg=-1 if i%240<120 else 1;v=.06
        if 280<=i<300 and i%2==0:v=.008
        if i>=900:v=.002
        ws.append([i*10,sg*v,sg,1+i//240])
    wb.save(p)

def main():
    with TemporaryDirectory() as d:
        p=Path(d)/'test.xlsx';make_synthetic(p);stamp=p.stat().st_mtime_ns
        mapping=(1,2,3,0,1,0,'s','mA',None,'미지정'); thresholds=(5,40,6,90,5,3)
        a=cached_analysis(stamp,str(p),'demo',1,mapping,thresholds,True,'CCD (SUS | Li 무음극)','−I → +I',1,tuple(METRICS))
        assert [e.cycle for e in a.events]==[2,4] and a.events[1].kind.startswith('Hard'),a.events
        assert '1 mA/cm²' in next(m.text for m in a.metrics if m.key=='ccd')
        assert '100.0%' in next(m.text for m in a.metrics if m.key=='charge')
        assert '60 Ω' in next(m.text for m in a.metrics if m.key=='asr')
        args=(str(p),'demo',0,(1,),1,'continuous',None,1/3600,0,0)
        res=cached_curves(stamp,args);assert res.included==960 and cached_curves(stamp,args) is res
        for kind,expected,n in [('Soft',{1},240),('Hard',{1,2,3},720)]:
            ids,note=before_short_cycles(a,kind);assert ids==expected;assert sum(len(c.x) for c in filter_curves(res.curves,a,ids))==n
        assert not analyze(p,'stable',1,1,2,3,short=True).events
        assert before_short_cycles(analyze(p,'stable',1,1,2,3,short=True),'Hard')[0] is None
        assert not analyze(p,'demo',1,1,None,3,short=True).events
        pc=Path(d)/'chatter.xlsx';make_chatter(pc);b=analyze(pc,'chatter',1,1,2,3,short=True)
        print('chatter',[(e.kind,e.cycle,e.row,e.reason) for e in b.events]);assert b.events[0].cycle==2 and b.events[0].kind.startswith('Soft');assert '급변' in b.events[0].reason or '급락' in b.events[0].reason;assert b.events[-1].kind.startswith('Hard') and b.events[-1].cycle==4
        # same-phase progression: short dips then sustained collapse, no artificial step boundary
        n=400;v=np.full(n,.06);v[80:100:2]=.012;v[200:]=.002;c=np.ones(n);ids=np.ones(n)
        z=analyze('', '',1,0,1,2,raw_array=np.column_stack((v,c,ids)),short=True)
        assert z.events[0].kind.startswith('Soft') and z.events[-1].kind.startswith('Hard'),z.events
        assert before_short_cycles(z,'Hard')[0]==set()
        xx,yy=preview_xy(res.curves[0],80);assert len(xx)<960 and xx[0]==0 and xx[-1]==res.curves[0].x[-1]
    reply={'candidates':[{'content':{'parts':[{'text':'hidden thought','thought':True},{'text':'테스트 결과'}]},'finishReason':'STOP'}]}
    with patch('urllib.request.urlopen',return_value=io.BytesIO(json.dumps(reply).encode())) as m:
        assert diagnose('dummy',DEFAULT_MODEL,'CCD','anonymous data')=='테스트 결과';req=m.call_args.args[0];assert req.full_url.endswith(':generateContent') and 'dummy' not in req.full_url and req.get_header('X-goog-api-key')=='dummy' and 'anonymous data' in json.dumps(json.loads(req.data));assert 'tools' not in json.loads(req.data)
    print('v0.6 metrics, chatter, same-phase escalation, stable control, cutoff filters, mock Gemini API passed.')
if __name__=='__main__':main()
