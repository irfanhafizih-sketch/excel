import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from vals import vals
from openpyxl.utils import get_column_letter as CL
import b02
from collections import Counter
N=vals('../run/02_业务查询表.xlsx'); A=vals('../ov/01_水果进销存台账模板.xlsx'); B=vals('../ov/02_物料与周转物台账模板.xlsx')
def eq(a,b):
    if a==b: return True
    if isinstance(a,(int,float)) and isinstance(b,(int,float)): return abs(a-b)<0.006
    return False
def go(old,name,new,skip=()):
    o=old[name]; w=N[new]
    d=sorted((k,o.get(k),w.get(k)) for k in set(o)|set(w) if k[0]>2 and not eq(o.get(k),w.get(k)))
    z=[x for x in d if not (x[1] in (None,0.0) and x[2] in (None,0.0))]
    err=sum(1 for x in z if str(x[1]).startswith('#'))
    c=Counter(CL(k[1]) for k,_,_ in z)
    print(f'{new}: 旧 {len(o)} 新 {len(w)}，不同 {len(z)}（旧值是错误的 {err}），0/空差异 {len(d)-len(z)}', dict(c.most_common(12)))
    s=[x for x in z if not str(x[1]).startswith('#')]
    for k,a,b in s[:14]: print('    ',CL(k[1])+str(k[0]),str(a)[:44],'→',str(b)[:44])
    return s
if __name__=='__main__':
    only=sys.argv[1:]
    for n in b02.OLD1:
        if not only or b02.N1.get(n,n) in only: go(A,n,b02.N1.get(n,n))
    for n in b02.OLD2:
        if not only or b02.N2.get(n,n) in only: go(B,n,b02.N2.get(n,n))
