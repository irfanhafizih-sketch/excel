"""报表本里她自己选过、填过的格子（跟范本不一样的常数格）"""
import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
import warnings; warnings.simplefilter('ignore')
from openpyxl import Workbook,load_workbook
from report115 import build_report
def find(path):
    wb=Workbook(); wb.remove(wb.active); build_report(wb,ext=True)
    h=load_workbook(path); out=[]
    for a in h.worksheets:
        b=wb[a.title]
        for row in a.iter_rows():
            for c in row:
                v=c.value; t=b.cell(c.row,c.column)
                if type(t).__name__=='MergedCell' or type(c).__name__=='MergedCell': continue
                tv=t.value
                fa=isinstance(v,str) and v.startswith('='); fb=isinstance(tv,str) and tv.startswith('=')
                if not fa and (fb or v!=tv): out.append((a.title,c.coordinate,v,str(tv)[:50]))
                elif fa and not fb: out.append((a.title,c.coordinate,'公式 '+v[:40],str(tv)[:40]))
    return out
if __name__=='__main__':
    r=find(sys.argv[1]); print(len(r)); [print(x) for x in r[:60]]
