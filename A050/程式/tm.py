"""tm.py <file> <sheet!cell value>... : open without recalculation, then time one full recalculation and single-cell edits (single thread)"""
import sys,time,os; sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from linktest import Office,cell
o=Office()
try:
    t=time.time(); d=o.open(sys.argv[1],update=False); print(os.path.basename(sys.argv[1]),'打开 %.1f'%(time.time()-t),flush=True)
    d.enableAutomaticCalculation(True)
    for i in range(1):
        t=time.time(); d.calculateAll(); print('整本重算 %.1f'%(time.time()-t),flush=True)
    for a in sys.argv[2:]:
        s,rest=a.split('!'); ref,val=rest.split('=')
        c=d.Sheets.getByName(s).getCellRangeByName(ref)
        t=time.time()
        try: c.Value=float(val)
        except ValueError: c.String=val
        x=time.time()-t; print('改',a,'%.2f'%x,flush=True)
finally:
    o.close()
