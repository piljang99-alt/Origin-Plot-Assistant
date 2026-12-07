"""GUI integration checks. Requires Tk display; run with xvfb-run on Linux."""
import tkinter as tk,time,sys
from pathlib import Path
from PIL import ImageGrab
from app import App

def wait(root,a):
    end=time.monotonic()+30
    while time.monotonic()<end:
        root.update();time.sleep(.02)
        if not a.busy and a.analysis_pending is None:
            root.update();return
    raise RuntimeError('GUI timeout')

def main():
    root=tk.Tk();a=App(root);root.geometry('1520x970+0+0');root.update()
    a.open_demo();wait(root,a)
    assert a.result.included==1200 and a.ax.get_xlabel()=='Test time (h)'
    assert [t.get_text() for t in a.ax.get_legend().texts]==['Demo B (synthetic)']
    assert any('Soft short?' in t.get_text() for t in a.ax.texts)
    assert any('Hard short?' in t.get_text() for t in a.ax.texts)
    # Two sheets, independently colored and split by current direction.
    a.mode.set('전류 방향으로 분리 (Rest 제외)');a.mode_state();a.sample.set('Demo B — chatter');a.add_source()
    a.sheet.set('Data_A_stable');a.load_columns();a.mode.set('전류 방향으로 분리 (Rest 제외)');a.mode_state();a.sample.set('Demo A — stable');a.add_source();a.tabs.select(a.comparison_tab);a.preview();wait(root,a)
    assert a.result.included==2400 and len(a.result.curves)==20
    assert [t.get_text() for t in a.ax.get_legend().texts]==['Demo B — chatter','Demo A — stable']
    assert {c.color for c in a.result.curves if c.sample_id==0}=={'#4266b3'}
    assert {c.color for c in a.result.curves if c.sample_id==1}=={'#c65c4a'}
    # Use style dialog actual button (rename, hex and width).
    a.source_table.selection_set('1');a.edit_style(True);w=next(x for x in root.winfo_children() if isinstance(x,tk.Toplevel));frame=w.winfo_children()[0];entries=[x for x in frame.winfo_children() if isinstance(x,tk.ttk.Entry)];
    for entry,value in zip(entries,['Demo A — edited','#208a80','2.0']):entry.delete(0,'end');entry.insert(0,value)
    next(x for x in frame.winfo_children() if isinstance(x,tk.ttk.Button) and '적용' in x.cget('text')).invoke();wait(root,a)
    assert [t.get_text() for t in a.ax.get_legend().texts]==['Demo B — chatter','Demo A — edited']
    assert {c.color for c in a.result.curves if c.sample_id==1}=={'#208a80'} and {c.width for c in a.result.curves if c.sample_id==1}=={2.0}
    a.legend_on.set(False);a.refresh_style();root.update();assert a.ax.get_legend() is None
    a.legend_on.set(True);a.refresh_style();root.update();assert a.ax.get_legend() is not None
    a.canvas.draw();root.update();time.sleep(.1)
    if len(sys.argv)>1:ImageGrab.grab(bbox=(0,0,1520,970)).save(sys.argv[1])
    a.before_hard.set(True);a.short_filter_changed('Hard');wait(root,a);assert a.result.included==1920 # B 720 + A 1200
    root.destroy();print('v0.7 GUI demo, two samples, independent styling, legend toggle, pre-hard filter passed.')
if __name__=='__main__':main()
