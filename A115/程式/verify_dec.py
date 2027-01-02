"""合并验算档（或三本）的数 跟 三张原始表直接算的数 比"""
import json,sys,warnings,datetime as dt,collections as Co,os
warnings.simplefilter('ignore'); sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from fill_2026_12 import main as _m, bank, post, bank_row, post_row, BINDS, GS, YC
U=sys.argv[2].rstrip('/')+'/'      # verify_dec.py <合并验算档> <原表资料夹>
w=openpyxl.load_workbook(sys.argv[1],data_only=True,read_only=True); J=json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)),'indep.json')))
res=[]
def ck(n,a,b,tol=.005): res.append((n,a,b,isinstance(a,(int,float)) and abs(a-b)<tol if isinstance(b,(int,float)) else a==b))
s=w['平台统计']; R=list(s.iter_rows(min_row=4,max_row=19,max_col=24,values_only=True)); h=[str(x).replace('\n','') if x else '' for x in R[0]]; z=dict(zip(h,R[-1]))
col=lambda k: next(v for n,v in z.items() if n.startswith(k))
ck('订单数',col('订单数'),J['订单数']); ck('尖峰电量',col('尖峰电量'),J['尖期电量'],.001); ck('峰',col('峰电量'),J['峰期电量'],.001); ck('平',col('平电量'),J['平期电量'],.001); ck('谷',col('谷电量'),J['谷期电量'],.001)
ck('订单金额',col('订单金额'),J['订单金额']); ck('授信',col('其中授信'),J['授信']); ck('微信',col('其中微信'),J['微信']); ck('微信手续费',col('微信手续费'),J['微信手续费'])
print('平台统计 提示:',z.get('问题提示')); print('没绑定',col('没绑定的'))
s=w['资金台帐']; L=[r for r in s.iter_rows(min_row=4,max_row=1260,max_col=17,values_only=True) if r[0] not in(None,'')]
ck('资金台帐行数',len(L),686+551)
log=[(GS,n) for n in bank(U+'38df499e-___________________.xlsx')]+[(YC,n) for n in post(U+'6a8eada9-___________.xlsx')]
bad=[(i,r[5],n['b']) for i,(r,(a,n)) in enumerate(zip(L[686:],log)) if r[1]!=a or abs((r[5] or 0)-n['b'])>.005]; ck('每一行余额跟流水一样（不一样的行数）',len(bad),0)
red=Co.Counter(r[16] for r in L if r[16]); print('资金台帐 提示:',red.most_common(5)); print('凭证号',L[686][15],L[798][15],L[-1][15])
H=w['首页']; 
for r in H.iter_rows(min_row=5,max_row=44,max_col=5,values_only=True):
    v=[x for x in r if x not in(None,'')]
    if v: print('首页',[round(x,2) if isinstance(x,float) else str(x)[:30] for x in v][:6])
for n,a,b,ok in res: print('✓' if ok else '✗',n,a,b)
