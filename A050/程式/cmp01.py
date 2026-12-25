import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from vals import vals
from openpyxl.utils import get_column_letter as CL
N=vals('../calc/01_业务录入表.xlsx'); A=vals('../ov/01_水果进销存台账模板.xlsx'); B=vals('../ov/02_物料与周转物台账模板.xlsx')
import b01
def eq(a,b):
    if a==b: return True
    if isinstance(a,(int,float)) and isinstance(b,(int,float)): return abs(a-b)<0.006
    return False
for n,cap in b01.ROWS.items():
    o=(A if n in A else B)[n]; w=N[n]
    keys=[k for k in set(o)|set(w) if 4<=k[0]<4+cap]
    d=sorted((k,o.get(k),w.get(k)) for k in keys if not eq(o.get(k),w.get(k)))
    print(n,'有值',sum(1 for k in o if k[0]>3),'不同',len(d),[(CL(k[1])+str(k[0]),str(a)[:22],str(b)[:22]) for k,a,b in d[:40]])
