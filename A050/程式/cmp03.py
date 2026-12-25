import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from vals import vals
from openpyxl.utils import get_column_letter as CL
N=vals('../run/03_财务账套与报表模板.xlsx'); O=vals('../ov/03_财务账套与报表模板.xlsx')
z=lambda x: round(x,2) if isinstance(x,(int,float)) else (0 if x in (None,'',' ') else x)
def tab(d,r1,r2,key,cols):
    t={}
    for r in range(r1,r2+1):
        k=tuple(d.get((r,c)) for c in key)
        if k[0] in (None,''): continue
        i=0; kk=k+(0,)
        while kk in t: i+=1; kk=k+(i,)
        t[kk]=[z(d.get((r,c))) for c in cols]
    return t
def cmp(n,o,nw,key,cols,show=8):
    a=tab(O[n],*o,key,cols); b=tab(N[n],*nw,key,cols)
    A=[k for k in a if k not in b]; B=[k for k in b if k not in a]; D=[k for k in a if k in b and a[k]!=b[k]]
    print(f'{n} {o}: 旧{len(a)} 新{len(b)} 只旧{len(A)} 只新{len(B)} 不同{len(D)}')
    for k in A[:show]: print('   只旧',k,[x for x in a[k] if x])
    for k in B[:show]: print('   只新',k,[x for x in b[k] if x])
    for k in D[:show]: print('   不同',k,[(CL(c),x,y) for c,x,y in zip(cols,a[k],b[k]) if x!=y])
R=lambda a,b:list(range(a,b+1))
cmp('收入月度汇总',(7,307),(7,307),(1,),R(2,14))
cmp('支出月度汇总',(7,307),(7,307),(1,),R(2,14))
cmp('费用月度支出汇总',(7,207),(7,207),(1,),R(2,14))
cmp('费用月度明细汇总',(7,207),(7,207),(1,),R(2,3))
cmp('费用月度明细汇总',(7,2006),(7,2006),(5,7,8,9,10),(6,11,12,13))
cmp('家用月度支出汇总',(9,59),(9,59),(1,),R(2,14)); cmp('家用月度支出汇总',(64,264),(64,264),(1,),R(2,14))
cmp('家用月度明细汇总',(7,57),(7,57),(1,),R(2,6)); cmp('家用月度明细汇总',(60,260),(60,260),(1,),R(2,6)); cmp('家用月度明细汇总',(7,2006),(7,2006),(8,10,11,12,13),(9,14,15))
cmp('国外费用汇总',(7,37),(7,37),(1,),R(2,6)); cmp('国外费用汇总',(7,606),(7,606),(8,10,11),(9,12,13,14))
cmp('借款汇总',(8,38),(8,58),(1,),R(2,7)); cmp('借款汇总',(42,72),(62,112),(1,),R(2,7)); cmp('借款汇总',(8,307),(8,607),(8,10,11,13,14),(9,12))
cmp('资金与往来余额表',(6,27),(6,27),(1,),R(2,7)); cmp('资金与往来余额表',(33,333),(33,333),(1,),R(2,8))
cmp('应收应付汇总表',(7,307),(7,307),(2,),R(3,12)); cmp('往来对账单明细',(7,307),(7,307),(2,),R(3,10)); cmp('应付账款明细',(7,207),(7,207),(2,),R(3,10))
cmp('科目余额表',(4,154),(4,204),(2,),R(5,10),20)
cmp('资产负债表',(5,37),(5,37),(1,),(3,4),20); cmp('资产负债表',(5,30),(5,30),(5,),(7,8),20); cmp('利润表',(5,17),(5,17),(1,),(3,4),20)
