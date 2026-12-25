import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from vals import vals
import json
from collections import defaultdict, Counter
N=vals('../run/02_业务查询表.xlsx'); A=vals('../ov/01_水果进销存台账模板.xlsx'); B=vals('../ov/02_物料与周转物台账模板.xlsx'); C=vals('../ov/03_财务账套与报表模板.xlsx')
n=lambda v: v if isinstance(v,(int,float)) else 0
def table(w,rows): 
    d={}
    for r in rows:
        k=(w.get((r,2)),w.get((r,3)))
        if k[0] and (n(w.get((r,4))) or n(w.get((r,7)))): d[k]=tuple(round(n(w.get((r,c))),2) for c in (4,6,7,8))
    return d
o=table(A['财务取数接口'],range(4,200)); w=table(N['水果财务取数接口'],range(4,300))
print('水果财务接口：旧',len(o),'新',len(w))
for k in sorted(set(o)|set(w),key=str):
    if o.get(k)!=w.get(k): print('  ',k,o.get(k),w.get(k))
# partners
def part(w,r0,r1): return {(w[(r,2)],w.get((r,3))):tuple(round(n(w.get((r,c))),2) for c in (4,5,7,8)) for r in range(r0,r1) if w.get((r,2))}
o=part(A['财务取数接口'],207,507); fin=json.load(open(__import__('os').environ.get('A050_TMP','/tmp/a050')+'/fin.json')); w=part(N['水果财务取数接口'],fin['partner'],fin['last']+1)
print('往来：旧',len(o),'新',len(w),[(k,o.get(k),w.get(k)) for k in set(o)|set(w) if o.get(k)!=w.get(k)][:6])
# material cost by month
o,w=B['物料成本接口'],N['物料成本接口']
print('物料成本 旧/新(月:发泡网数量,成本,其他数量,成本,合计)')
for r in range(4,10): print('  ',o.get((r,1)),[o.get((r,c)) for c in range(2,7)],'|',w.get((r,1)),[w.get((r,c)) for c in range(2,7)])
# ledger
L=C['往来业务明细']; X=N['往来取数接口']
old=Counter(); new=Counter(); key=lambda t:tuple(round(v,2) if isinstance(v,float) else v for v in t)
rows={}
for r in range(4,19004):
    if L.get((r,1)) in ('02包装','02筐子','01果品','02装筐费','02使用费') and n(L.get((r,11))):
        t=key([L.get((r,c)) for c in (1,2,3,4,5,6,7,8,9,10,11,14,15)]); old[t]+=1
for r in range(4,4004):
    if X.get((r,1)): t=key([X.get((r,c)) for c in range(1,14)]); new[t]+=1
d1=old-new; d2=new-old
print('往来：旧有金额',sum(old.values()),'新',sum(new.values()),'只在旧',sum(d1.values()),'只在新',sum(d2.values()))
for t in list(d1)[:8]: print('  旧',t)
for t in list(d2)[:14]: print('  新',t)
