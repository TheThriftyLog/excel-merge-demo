# Generates three synthetic "hand-maintained" source sheets for the demo.
# All fictional. Two panels, a handful of devices. Intentionally seeded with a
# couple of realistic mistakes so the merge tool has something to catch.
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

HDR = PatternFill("solid", fgColor="1F3B57")
def sheet(path, title, cols, rows):
    wb=Workbook(); ws=wb.active; ws.title=title
    for j,h in enumerate(cols,1):
        c=ws.cell(row=1,column=j,value=h); c.font=Font(bold=True,color="FFFFFF"); c.fill=HDR
    for i,r in enumerate(rows,2):
        for j,v in enumerate(r,1): ws.cell(row=i,column=j,value=v)
    for j,col in enumerate("ABCDEFG"[:len(cols)]):
        ws.column_dimensions[col].width=max(12,len(cols[j])+3)
    wb.save(path)

# ---- IO list: one row per IO point ----
sheet("project_sheets/io_list.xlsx","IO List",
    ["Device Tag","IO Address","Signal Type","Description","Panel"],
    [["-B1","%I0.0","DI","Infeed proximity sensor","PANEL-A"],
     ["-B2","%I0.1","DI","Tank level switch","PANEL-A"],
     ["-S1","%I0.2","DI","E-stop, main","PANEL-A"],
     ["-K1","%Q0.0","DO","Pump contactor","PANEL-A"],
     ["-H1","%Q0.1","DO","Panel heater","PANEL-A"],
     ["-K2","%Q0.0","DO","Fan contactor","PANEL-B"],   # dup with -M1 below (same panel+addr)
     ["-M1","%Q0.0","DO","Conveyor VFD run","PANEL-B"], # <-- collides with -K2 on %Q0.0 / PANEL-B
     ["-B3","%IW64","AI","Line pressure xmtr","PANEL-B"]])

# ---- Load calc: one row per powered device ----
sheet("project_sheets/load_calc.xlsx","Load Calc",
    ["Device Tag","Voltage (V)","Current (A)","Panel"],
    [["-A1",24,0.8,"PANEL-A"],       # PLC CPU
     ["-T1",120,3.0,"PANEL-A"],      # 24V power supply primary
     ["-K1",24,0.20,"PANEL-A"],
     ["-H1",240,2.10,"PANEL-A"],
     ["-K2",24,0.20,"PANEL-B"],
     ["-M1",480,12.0,"PANEL-B"],
     ["-B3",24,0.05,"PANEL-B"]])
     # note: -B1, -B2, -S1 intentionally absent -> merge should flag "no load data"

# ---- Heat calc: one row per heat-dissipating device ----
sheet("project_sheets/heat_calc.xlsx","Heat Calc",
    ["Device Tag","Heat Dissipation (W)","Panel"],
    [["-A1",5,"PANEL-A"],
     ["-T1",18,"PANEL-A"],
     ["-K1",3,"PANEL-A"],
     ["-H1",0,"PANEL-A"],
     ["-K2",3,"PANEL-B"],
     ["-M1",45,"PANEL-B"],
     ["-B3",1,"PANEL-B"]])
print("dummy sheets written")
