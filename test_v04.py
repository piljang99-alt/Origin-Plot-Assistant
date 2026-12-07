from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import Workbook
from plot_core import read_curves, Curve
from cell_analysis import analyze, filter_curves, parse_cycles
from origin_bridge import send
from test_bridge import Mock

def make_synthetic(path):
    wb=Workbook(); ws=wb.active;ws.title='demo'; ws.append(['Test time (s)','Voltage (V)','Current (mA)','Cycle'])
    # 4 cycles, each 120 samples per half-cycle; one soft event then sustained collapse.
    for i in range(960):
        k=i//240+1; sign=-1 if i%240<120 else 1; v=.06
        if 300<=i<330:v=.012
        if i>=780:v=.003
        ws.append([i*30,sign*v,sign,k])
    ws=wb.create_sheet('stable');ws.append(['Test time (s)','Voltage (V)','Current (mA)','Cycle'])
    for i in range(960):ws.append([i*30,(-1 if i%240<120 else 1)*.004,(-1 if i%240<120 else 1),i//240+1])
    wb.save(path)

def main():
    with TemporaryDirectory() as d:
        p=Path(d)/'demo.xlsx';make_synthetic(p)
        a=analyze(p,'demo',1,1,2,3,short=True);print([(e.kind,e.row,e.cycle,e.reason) for e in a.events]);assert set(a.cycles)=={1,2,3,4} and a.paired=={1,2,3,4}
        assert len(a.events)==2 and a.events[0].kind.startswith('Soft') and a.events[1].kind.startswith('Hard');assert a.events[0].row==302 and a.events[1].row==782
        assert not analyze(p,'stable',1,1,2,3,short=True).events
        b=analyze(p,'demo',1,1,2,None,short=False);assert b.cycles==a.cycles and b.paired==a.paired
        c=analyze(p,'demo',1,1,None,3,short=True);assert not c.events and '판정 보류' in c.note
        r=read_curves(p,'demo',0,(1,),1,'continuous',None,1/3600); assert r.included==960
        f=filter_curves(r.curves,a,parse_cycles('1,3-4')); assert len(f)==3 and sum(len(c.x) for c in f)==720 and f[0].x[0]==0 and f[-1].y[-1]==.003
        # no alteration to values; exported subset is the same exact points
        mock=Mock(); curves=[Curve('A',f[0].x,f[0].y,f[0].first_row,f[0].last_row,1,'#4266b3'),Curve('B',f[1].x,f[1].y,f[1].first_row,f[1].last_row,1,'#c65c4a')];_,_,count,w=send(mock,curves,'Test time (h)','Voltage (V)');assert count==2 and not w and any('set %C -c color' in x for x in mock.commands)
    print('Synthetic soft/hard, no false low-voltage flag, cycle filtering, and mock multiple-source export passed.')
if __name__=='__main__':main()
