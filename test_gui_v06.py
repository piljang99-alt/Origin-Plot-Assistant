import tkinter as tk,time,sys,os
from pathlib import Path
from tempfile import TemporaryDirectory
from PIL import ImageGrab
sys.path.insert(0,os.getcwd())
from app import App
from test_v06 import make_chatter
from test_v04 import make_synthetic

def wait(root,a):
    end=time.monotonic()+25
    while time.monotonic()<end:
        root.update();time.sleep(.02)
        if not a.busy and a.analysis_pending is None:
            root.update();return
    raise RuntimeError('GUI timeout')
with TemporaryDirectory() as d:
    p=Path(d)/'Demo_cell.xlsx';make_chatter(p)
    root=tk.Tk();a=App(root);root.geometry('1420x940+0+0');root.update();a.open_path(str(p));a.protocol.set('SUS | Li 무음극 half-cell');a.short_on.set(True);a.count_on.set(True);a.metric_vars['polar'].set(True);a.tabs.select(a.analysis_tab);a.preview();wait(root,a)
    assert a.result.included==1200,a.result
    assert any('Soft short?' in t.get_text() for t in a.ax.texts),[t.get_text() for t in a.ax.texts]
    assert any('Hard short?' in t.get_text() for t in a.ax.texts),[t.get_text() for t in a.ax.texts]
    a.canvas.draw();root.update();time.sleep(.15);ImageGrab.grab(bbox=(0,0,1420,940)).save(str(Path(d)/'preview.png'))
    a.before_soft.set(True);a.short_filter_changed('Soft');wait(root,a);assert a.result.included==240,a.result.included
    a.before_hard.set(True);a.short_filter_changed('Hard');wait(root,a);assert a.result.included==720,a.result.included and not a.before_soft.get()
    a.canvas.draw();root.update();time.sleep(.1);ImageGrab.grab(bbox=(0,0,1420,940)).save(str(Path(d)/'before_hard.png'))
    a.before_hard.set(False);a.short_filter_changed('Hard');wait(root,a);assert a.result.included==1200
    a.filter_on.set(True);a.filter_changed();root.update();a.cycle_vars[2].set(True);a.cycle_changed();root.after(250,lambda:None);end=time.monotonic()+.6
    while time.monotonic()<end:root.update();time.sleep(.02)
    assert a.result.included==240,a.result.included
    if getattr(a,'cycle_dialog',None):a.cycle_dialog.destroy()
    root.destroy()
print('GUI: short annotation and pre-short cycle filters, restore and checkbox filters passed.')
