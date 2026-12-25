"""verify.py <dir> : independent figures from the entry books against the report books"""
import sys,datetime; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from vals import vals
from collections import defaultdict
D=sys.argv[1]
A,B,C,G=(vals(f'{D}/{n}.xlsx') for n in ('01_业务录入表','02_业务查询表','03_财务账套与报表模板','05_财务录入表'))
E={'#N/A','#VALUE!','#REF!','#DIV/0!','#NAME?','#NUM!','#NULL!'}
for n,V in (('01',A),('02',B),('03',C),('05',G)):
    e=[(s,k,x) for s,d in V.items() for k,x in d.items() if isinstance(x,str) and x in E]; print(n,'错误格',len(e),e[:4])
z=lambda x:x if isinstance(x,(int,float)) else 0
ok=lambda t,a,b:print('  ✔' if abs(a-b)<0.02 else '  ✘',t,round(a,2),round(b,2))
d0=datetime.date(1899,12,30); ym=lambda s:(lambda d:d.year*12+d.month)(d0+datetime.timedelta(int(s)))
rows=lambda d,c:[r for (r,k),v in d.items() if k==c and r>3 and v not in (None,'') and not str(d.get((r,1),'')).startswith('▲')]
print('02 主页',B['主页'].get((6,3))); 
for r in range(9,17): print('  ',[B['主页'].get((r,c)) for c in (2,4,5,6,7,8)])
i=A['原料入库明细']; s=sum(z(i.get((r,8)))*z(i.get((r,10))) for r in rows(i,2)); m=B['取_原料入库']; ok('入库总重',s,sum(z(m.get((r,11))) for r in range(4,5004)))
k=B['库存结余']; own=lambda n:[[k.get((r,c)) for c in range(1,14)] for r in range(4,404) if k.get((r,2))==n or k.get((r,1))==n]
print('  测试甲/乙 库存',own('测试甲'),own('测试乙'))
l=B['往来取数接口']; L=defaultdict(float)
for r in range(4,4004):
    if l.get((r,1)): L[(l[(r,1)],l[(r,5)])]+=z(l.get((r,11)))
b=A['包装物料出入库明细']; q=lambda r:z(b.get((r,13)))
ok('包装应收',L[('02包装','应收')],sum((z(b.get((r,10)))-z(b.get((r,11))))*q(r) for r in rows(b,5) if b.get((r,8)) in ('销售出库','领用出库','退回入库')))
ok('包装应付',L[('02包装','应付')],sum(z(b.get((r,9)))*q(r) for r in rows(b,5) if b.get((r,8))=='采购入库'))
w=A['周转筐出入库明细']; ok('筐子应收',L[('02筐子','应收')],sum(z(w.get((r,11)))*z(w.get((r,16))) for r in rows(w,4) if w.get((r,6))=='销售出库'))
ok('筐子应付',L[('02筐子','应付')],sum(z(w.get((r,8)))*z(w.get((r,16))) for r in rows(w,4) if w.get((r,6))=='采购入库'))
h=C['主页']; print('03 主页',h.get((6,3)))
for r in list(range(9,16)): print('  ',[h.get((r,c)) for c in (2,4,5,6,7,8)])
for r in range(19,28): print('  ',h.get((r,2)),'|',h.get((r,3)))
j=G['资金日记账']; R=rows(j,3)
ok('日记账收入',sum(z(j.get((r,8))) for r in R if j.get((r,6))!='账户互转'),z(C['资金与往来余额表'].get((28,2))) if not z(C['资金与往来余额表'].get((2,2))) else sum(z(C['取_资金日记账'].get((r,8))) for r in range(4,7004) if C['取_资金日记账'].get((r,6))!='账户互转'))
# profit per month from the voucher list, against the closing sheet engine and the opening of the year
v=C['记账凭证']; ka={G['科目表'].get((r,2)):G['科目表'].get((r,3)) for r in range(4,204)}
P=defaultdict(float); Y=defaultdict(float); T=defaultdict(float); n=0
for r in range(4,16504):
    if v.get((r,1)) in (None,''): continue
    n+=1; a=v.get((r,5)); x=z(v.get((r,9)))-z(v.get((r,8))); src=v.get((r,15)); 
    T[a]+=x
    if ka.get(a)=='损益' and src!='结转' and z(v.get((r,2))): P[ym(v[(r,2)])]+=x
    if a=='利润分配—未分配利润': Y[ym(v[(r,2)])]+=x
f=lambda t:f'{(t-1)//12}-{(t-1)%12+1:02d}'
print('凭证行',n,'每月利润',{f(t):round(x,2) for t,x in sorted(P.items())}); print('年度结转',{f(t):round(x,2) for t,x in Y.items()})
import math
fy=defaultdict(float)
for t,x in P.items():
    y,mo=(t-1)//12,(t-1)%12+1; fy[y if mo<=7 else y+1]+=x
print('按年度(8月~次年7月)独立合计',{k:round(x,2) for k,x in fy.items()}); print('本年利润余额',round(T['本年利润'],2),'未分配利润',round(T['利润分配—未分配利润'],2),'损益科目余额合计',round(sum(x for a,x in T.items() if ka.get(a)=='损益'),2))
u=C['利润表']; print('利润表 净利润',u.get((17,3)),u.get((17,4)),'期间',u.get((3,2)),u.get((3,4)))
print('结转损益 起始',C['结转损益'].get((2,2)),[C['结转损益'].get((r,3)) for r in range(6,19)],C['结转损益'].get((18,6)),C['结转损益'].get((18,8)),C['结转损益'].get((19,1)))
