"""Mouse-wheel navigation, right-click mode cycle, left drag tools."""
from matplotlib.backends.backend_tkagg import NavigationToolbar2Tk
from matplotlib.backend_bases import MouseButton
import math
MODES=('normal','zoom','pan')
class PreviewToolbar(NavigationToolbar2Tk):
    def pan(self,*args):
        super().pan(*args)
        if hasattr(self,'mode_changed'): self.mode_changed()
    def zoom(self,*args):
        super().zoom(*args)
        if hasattr(self,'mode_changed'): self.mode_changed()
    # The built-in right-drag zoom conflicts with the requested mode switch.
    def press_pan(self,event):
        if event.button==MouseButton.LEFT: super().press_pan(event)
    def release_pan(self,event):
        if event.button==MouseButton.LEFT: super().release_pan(event)
    def press_zoom(self,event):
        if event.button==MouseButton.LEFT: super().press_zoom(event)
    def release_zoom(self,event):
        if event.button==MouseButton.LEFT: super().release_zoom(event)

class PreviewNavigation:
    def __init__(self,canvas,toolbar,ax,on_mode):
        self.canvas=canvas; self.toolbar=toolbar; self.ax=ax; self.on_mode=on_mode
        canvas.mpl_connect('scroll_event',self.scroll)
        canvas.mpl_connect('button_release_event',self.right_click)
        self.set_mode('normal')
    def current(self):
        s=str(self.toolbar.mode).lower()
        return 'pan' if 'pan' in s else 'zoom' if 'zoom' in s else 'normal'
    def set_mode(self,mode):
        current=self.current()
        if current!=mode:
            if current=='pan': self.toolbar.pan()
            elif current=='zoom': self.toolbar.zoom()
            if mode=='pan': self.toolbar.pan()
            elif mode=='zoom': self.toolbar.zoom()
        self.on_mode(self.current())
    def right_click(self,event):
        if event.button==MouseButton.RIGHT and event.inaxes is self.ax:
            self.set_mode(MODES[(MODES.index(self.current())+1)%3])
    def reset(self):
        self.set_mode('normal'); self.toolbar.update(); self.toolbar.push_current()
    def scroll(self,event):
        if event.inaxes is not self.ax or event.xdata is None or event.ydata is None: return
        if getattr(self.toolbar,'_pan_info',None) is not None or getattr(self.toolbar,'_zoom_info',None) is not None: return
        step=getattr(event,'step',0) or (1 if event.button=='up' else -1 if event.button=='down' else 0)
        if not step: return
        f=1.22**(-max(-8,min(8,step)))
        x0,x1=self.ax.get_xlim(); y0,y1=self.ax.get_ylim(); x,y=event.xdata,event.ydata
        new=(x+(x0-x)*f,x+(x1-x)*f,y+(y0-y)*f,y+(y1-y)*f)
        if not all(math.isfinite(v) for v in new) or new[0]==new[1] or new[2]==new[3]: return
        if self.toolbar._nav_stack() is None: self.toolbar.push_current()
        self.ax.set_xlim(new[:2]); self.ax.set_ylim(new[2:]); self.toolbar.push_current(); self.canvas.draw_idle()
