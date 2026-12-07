"""Reproducible fictional battery data, never measured research data."""
from pathlib import Path
from openpyxl import Workbook

def make_demo(path):
    wb=Workbook();wb.remove(wb.active)
    for title in ('Data_A_stable','Data_B_chatter','Data_C_CCD'):
        ws=wb.create_sheet(title);ws.append(['Test time (s)','Voltage (V)','Current (mA)','Cycle'])
        for i in range(1200):
            cycle=i//240+1;sg=-1 if i%240<120 else 1
            current=1.0 if title!='Data_C_CCD' else cycle*.5
            v=.045 if title=='Data_A_stable' else .060 if title=='Data_B_chatter' else .03*cycle
            if title=='Data_B_chatter':
                if 280<=i<300 and i%2==0:v=.008
                if i>=900:v=.002
            if title=='Data_C_CCD' and i>=900:v=.002
            ws.append([i*10,sg*v,sg*current,cycle])
    wb.save(path)

if __name__=='__main__':
    p=Path(__file__).resolve().parent/'examples'/'demo_cells.xlsx';p.parent.mkdir(exist_ok=True);make_demo(p);print(p.name)
