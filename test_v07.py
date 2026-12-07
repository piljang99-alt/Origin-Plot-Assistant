"""Regression: plot boundaries, duplicate names, legend references, options, and demo."""
from pathlib import Path
from plot_core import Curve,read_curves
from origin_bridge import send,sample_ranges,legend_command
from test_bridge import Mock
from cell_analysis import analyze,before_short_cycles

def main():
    curves=[Curve('curve '+str(i),[0.,1.],[0.,1.],2,3,1, '#4266b3' if i<3 else '#c65c4a',0 if i<3 else 1,'same display name',1.5) for i in range(5)]
    ranges=sample_ranges(curves)
    assert [(lo,hi) for _,lo,hi,_ in ranges]==[(1,3),(4,5)]
    a=Mock();_,_,n,w=send(a,curves,'Capacity','Voltage');assert n==5 and not w
    assert [x for x in a.commands if x.startswith('layer -g ')]==['layer -g 1 3;','layer -g 4 5;']
    cmd=next(x for x in a.commands if x.startswith('label -sl'))
    assert r'\l(1) same display name\n\l(4) same display name' in cmd and r'\l(2)' not in cmd
    assert any('set %C -w 750;' in x for x in a.commands)
    assert any('legend.x=layer.x.to' in x for x in a.commands)
    a=Mock();send(a,curves,'X','Y',group=False,legend=False);assert not any(x.startswith('layer -g ') or x.startswith('label -sl') for x in a.commands);assert 'label -r legend;' in a.commands
    # A source with all cycles filtered out has no legend entry; next visible source starts at plot 1.
    assert sample_ranges(curves[3:])[0][1:3]==(1,2)
    p=Path(__file__).parent/'examples'/'demo_cells.xlsx'
    a=analyze(p,'Data_A_stable',1,1,2,3,short=True);assert not a.events
    b=analyze(p,'Data_B_chatter',1,1,2,3,short=True);assert [(x.kind.split()[0],x.cycle) for x in b.events]==[('Soft',2),('Hard',4)]
    assert before_short_cycles(b,'Hard')[0]=={1,2,3}
    r=read_curves(p,'Data_B_chatter',0,(1,),1,'current',2,1/3600);assert r.included==1200 and len(r.curves)==10
    print('v0.7: sample ranges, duplicate names, legend links, width, options, demo data passed (COM mock).')
if __name__=='__main__':main()
