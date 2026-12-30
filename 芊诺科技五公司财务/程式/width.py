"""哪一栏的数字会显示成 ###：python3 -I width.py 成品.xlsx …"""
import openpyxl,warnings,sys,datetime as dt; warnings.filterwarnings('ignore'); from openpyxl.utils import get_column_letter as L
for f in sys.argv[1:]:
    wb=openpyxl.load_workbook(f,data_only=True)
    for ws in wb:
        if ws.sheet_state!='visible': continue
        bad={}; W={}
        for k,c in ws.column_dimensions.items():
            for i in range(c.min or 1,(c.max or 1)+1): W[L(i)]=0 if c.hidden else (c.width or 8.43)
        mg={c for r in ws.merged_cells.ranges for row in r.rows for c in row}
        for row in ws.iter_rows():
            for c in row:
                v=c.value
                if not isinstance(v,(int,float,dt.datetime)) or isinstance(v,bool) or (c.row,c.column) in mg: continue
                w=W.get(c.column_letter,8.43)
                if w==0: continue
                nf=c.number_format or ''; s=11 if isinstance(v,dt.datetime) else len(f'{v:,.2f}') if '.00' in nf else len(f'{v:,.0f}') if '#' in nf else len(str(v))
                need=s*(1.12 if c.font.b else 1.0)*(c.font.sz or 10)/10.5+.8
                if need>w and need>bad.get(c.column_letter,(0,))[0]: bad[c.column_letter]=(round(need,1),round(w,1),c.coordinate,str(v)[:18])
        if bad: print(ws.title,bad)
