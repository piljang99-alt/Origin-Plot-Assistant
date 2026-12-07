"""Simulated COM server tests only; Windows Origin still needs diagnostic plot."""
import re
from plot_core import Curve
from origin_bridge import send,test_plot
class Mock:
    def __init__(self,fail2d=False,skipplot=False): self.data={}; self.vars={}; self.commands=[]; self.n=0; self.fail2d=fail2d; self.skipplot=skipplot
    def CreatePage(self,t,n,template): return n
    def PutWorksheet(self,b,vals,r,c):
        if isinstance(vals[0],tuple):
            if self.fail2d:return False
            for i,row in enumerate(vals):
                for j,v in enumerate(row): self.data[r+i,c+j]=v
        else:
            for i,v in enumerate(vals): self.data[r+i,c]=v
        return True
    def Execute(self,cmd,context=None):
        self.commands.append(cmd)
        if cmd.startswith('plotxy') and not self.skipplot:self.n+=1
        if cmd.startswith('layer -c'):self.vars['opaPlotCount']=self.n
        for var,col,row in re.findall(r'(opa\w+)=col\((\d+)\)\[(\d+)\]',cmd):self.vars[var]=self.data[int(row)-1,int(col)-1]
        return True
    def LTVar(self,v): return self.vars[v]

def main():
    for fallback in [False,True]:
        a=Mock(fallback); cs=[Curve('one',[0.,1.,2.],[0.,3.,4.],1,3),Curve('two',[0.,1.],[5.,6.],4,5)]
        _,_,count,w=send(a,cs,'Capacity','Voltage','Line',(0,2,None,None)); assert count==2 and not w
        assert a.data=={(0,0):0.,(1,0):1.,(2,0):2.,(0,1):0.,(1,1):3.,(2,1):4.,(0,2):0.,(1,2):1.,(0,3):5.,(1,3):6.}
        assert any('!(1,2)[1:3]' in c for c in a.commands)
    try: test_plot(Mock(skipplot=True))
    except RuntimeError as e: assert '실제 Origin 0개' in str(e)
    else: raise AssertionError('Missing plot count not caught')
    print('Mock 2D transfer, 1D fallback, range and plot count tests passed.')
if __name__=='__main__': main()
